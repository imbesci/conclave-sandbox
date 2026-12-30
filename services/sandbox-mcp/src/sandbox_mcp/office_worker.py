"""Isolated, credential-free worker for untrusted Office parsing, calculation, and mutation (H1, N9).

Supports two execution modes:
1. **Executor Sandbox mode (`run_office_in_executor`)** — preferred for all MCP tool calls:
   Streams an in-memory zipapp of `office.py` + `office_worker.py` and the request JSON over stdin
   into the task's isolated executor sandbox (`KubernetesBackend` Fargate microVM with zero SA token,
   zero `/var/run/secrets/conclave/*`, zero DNS, dedicated pod memory; `DockerBackend` `--network=none`
   container; or `LocalBackend` with `unshare -rn`, rlimits, and empty env). Nothing is written to `/work`.
2. **Hardened subprocess mode (`run_office_worker`)** — for standalone/unit invocation:
   Spawns a disposable child process with stripped env, bounded Rayon/Tokio/glibc threads/arenas,
   Linux `PR_SET_DUMPABLE=0`, OS `RLIMIT_CPU`/`RLIMIT_FSIZE`/`RLIMIT_AS`, and a parent wall-clock timeout.

Both modes enforce an `asyncio.Semaphore` concurrency cap (`CONCLAVE_OFFICE_MAX_CONCURRENT_WORKERS`, default 2)
so concurrent Office calls cannot stampede pod memory.
"""

from __future__ import annotations

import asyncio
import base64
import contextlib
import ctypes
import functools
import hashlib
import io
import json
import os
import resource
import shlex
import sys
import zipfile
from pathlib import Path
from typing import Any

from .office import (
    DeliverableProvenance,
    create_docx,
    create_pptx,
    create_xlsx,
    detect_office_family,
    export_office_content,
    inspect_office,
    inspect_pptx_template_bytes,
    mutate_docx,
    mutate_pptx,
    mutate_xlsx,
    preview_pptx_slides,
)

DEFAULT_WORKER_TIMEOUT_S = float(os.environ.get("CONCLAVE_OFFICE_WORKER_TIMEOUT_S", "30.0"))
DEFAULT_WORKER_MEM_MB = int(os.environ.get("CONCLAVE_OFFICE_WORKER_MEM_MB", "384"))
DEFAULT_WORKER_CPU_S = int(os.environ.get("CONCLAVE_OFFICE_WORKER_CPU_S", "30"))
DEFAULT_WORKER_FSIZE_MB = int(os.environ.get("CONCLAVE_OFFICE_WORKER_FSIZE_MB", "64"))
MAX_CONCURRENT_WORKERS = max(
    1,
    int(
        os.environ.get(
            "CONCLAVE_OFFICE_MAX_CONCURRENT",
            os.environ.get("CONCLAVE_OFFICE_MAX_CONCURRENT_WORKERS", "2"),
        )
    ),
)

_PREBAKED_MISMATCH_EXIT = 77
_PREBAKED_LATCH_MAX = 512
_OFFICE_MODULES = (
    "pptx_icons.py",
    "pptx_templates.py",
    "pptx_builder.py",
    "pptx_qa.py",
    "pptx_render.py",
    "sandbox_helpers.py",
    "office.py",
    "office_worker.py",
)

_SEMAPHORES: dict[int, asyncio.Semaphore] = {}


def _get_semaphore() -> asyncio.Semaphore:
    """Return a per-event-loop semaphore bounding concurrent Office worker invocations (N9)."""
    loop_id = id(asyncio.get_running_loop())
    sem = _SEMAPHORES.get(loop_id)
    if sem is None:
        sem = asyncio.Semaphore(MAX_CONCURRENT_WORKERS)
        _SEMAPHORES[loop_id] = sem
    return sem


class OfficeWorkerError(RuntimeError):
    """Failure of the isolated Office worker, on one line (never a raw Rust trace)."""


def disable_process_dumpable() -> None:
    """Set Linux `PR_SET_DUMPABLE=0` so child processes cannot read `/proc/<ppid>/environ` or ptrace (N9)."""
    if not sys.platform.startswith("linux"):
        return
    try:
        libc = ctypes.CDLL("libc.so.6")
        pr_set_dumpable = 4
        libc.prctl(pr_set_dumpable, 0, 0, 0, 0)
    except OSError:
        pass


def _apply_resource_limits() -> None:
    disable_process_dumpable()
    cpu_s = max(5, DEFAULT_WORKER_CPU_S)
    fsize = max(16, DEFAULT_WORKER_FSIZE_MB) * 1024 * 1024
    for rlimit_name, val in ((resource.RLIMIT_CPU, cpu_s), (resource.RLIMIT_FSIZE, fsize)):
        try:
            _soft, hard = resource.getrlimit(rlimit_name)
            cap = val if hard in (-1, resource.RLIM_INFINITY) else min(val, hard)
            resource.setrlimit(rlimit_name, (cap, hard))
        except (ValueError, OSError):
            pass
    # On Linux, enforce hard virtual address-space cap (with RAYON_NUM_THREADS=2 & MALLOC_ARENA_MAX=2 so
    # many-core hosts do not reserve gigabytes of per-thread glibc/Rayon arenas!).
    if sys.platform.startswith("linux") and hasattr(resource, "RLIMIT_AS"):
        mem_bytes = max(128, DEFAULT_WORKER_MEM_MB) * 1024 * 1024
        try:
            _, hard = resource.getrlimit(resource.RLIMIT_AS)
            cap = mem_bytes if hard in (-1, resource.RLIM_INFINITY) else min(mem_bytes, hard)
            resource.setrlimit(resource.RLIMIT_AS, (cap, hard))
        except (ValueError, OSError):
            pass


def _prov_from_dict(d: dict[str, Any] | None) -> DeliverableProvenance | None:
    if not d:
        return None
    return DeliverableProvenance(
        space_id=str(d["space_id"]),
        epoch=int(d["epoch"]),
        task_id=str(d["task_id"]),
        root_task_id=str(d["root_task_id"]),
        sources=list(d.get("sources") or []),
        generated_at=str(d.get("generated_at") or "2026-01-01T00:00:00Z"),
    )


def _dispatch(req: dict[str, Any]) -> dict[str, Any]:
    action = str(req["action"])
    params = dict(req.get("params") or {})
    raw_b64 = req.get("data_b64")
    data = base64.b64decode(raw_b64) if raw_b64 is not None else b""
    prov = _prov_from_dict(req.get("provenance"))

    if action == "inspect":
        return {"ok": True, "result": inspect_office(data, **params)}

    if action == "inspect_pptx_template":
        return {"ok": True, "result": inspect_pptx_template_bytes(data, **params)}

    if action == "preview_slides":
        return {"ok": True, "result": preview_pptx_slides(data, **params)}

    if action == "export_content":
        return {"ok": True, "result": export_office_content(data, **params)}

    if action == "create":
        if prov is None:
            raise ValueError("missing provenance")
        fmt = str(params.pop("format")).lower()
        if fmt == "xlsx":
            out_bytes, meta = create_xlsx(provenance=prov, **params)
        elif fmt == "docx":
            out_bytes, meta = create_docx(provenance=prov, **params)
        elif fmt == "pptx":
            raw_blobs = params.pop("asset_blobs_b64", None)
            blob_map: dict[str, bytes] = (
                {str(k): base64.b64decode(v) for k, v in raw_blobs.items()}
                if isinstance(raw_blobs, dict)
                else {}
            )
            tpl_b64 = params.pop("template_b64", None)
            tpl_key = params.pop("template_key", None)
            if tpl_key is not None and str(tpl_key) in blob_map:
                params["template_bytes"] = blob_map[str(tpl_key)]
            elif tpl_b64 is not None:
                params["template_bytes"] = base64.b64decode(tpl_b64)
            logo_b64 = params.pop("logo_b64", None)
            logo_key = params.pop("logo_key", None)
            if logo_key is not None and str(logo_key) in blob_map:
                params["logo_bytes"] = blob_map[str(logo_key)]
            elif logo_b64 is not None:
                params["logo_bytes"] = base64.b64decode(logo_b64)
            logo_dark_b64 = params.pop("logo_dark_b64", None)
            logo_dark_key = params.pop("logo_dark_key", None)
            if logo_dark_key is not None and str(logo_dark_key) in blob_map:
                params["logo_dark_bytes"] = blob_map[str(logo_dark_key)]
            elif logo_dark_b64 is not None:
                params["logo_dark_bytes"] = base64.b64decode(logo_dark_b64)
            simg_keys = params.pop("slide_image_keys", None)
            simgs_b64 = params.pop("slide_images_b64", None)
            if isinstance(simg_keys, dict):
                params["slide_images"] = {
                    int(k): blob_map[str(v)] for k, v in simg_keys.items() if str(v) in blob_map
                }
            elif isinstance(simgs_b64, dict):
                params["slide_images"] = {int(k): base64.b64decode(v) for k, v in simgs_b64.items()}
            cfont_keys = params.pop("custom_font_keys", None)
            cfonts_b64 = params.pop("custom_fonts_b64", None)
            if isinstance(cfont_keys, list):
                params["custom_fonts"] = [
                    (str(fn), blob_map[str(fk)]) for fn, fk in cfont_keys if str(fk) in blob_map
                ]
            elif isinstance(cfonts_b64, list):
                params["custom_fonts"] = [(str(fn), base64.b64decode(fb)) for fn, fb in cfonts_b64]
            out_bytes, meta = create_pptx(provenance=prov, **params)
        else:
            raise ValueError("unsupported format")
        return {"ok": True, "data_b64": base64.b64encode(out_bytes).decode("ascii"), "meta": meta, "format": fmt}

    if action == "mutate":
        filename = params.pop("filename", None)
        raw_blobs = params.pop("asset_blobs_b64", None)
        blob_map: dict[str, bytes] = (
            {str(k): base64.b64decode(v) for k, v in raw_blobs.items()}
            if isinstance(raw_blobs, dict)
            else {}
        )
        pack_tpl_key = params.pop("pack_template_key", None)
        if pack_tpl_key is not None and str(pack_tpl_key) in blob_map:
            params["pack_template_bytes"] = blob_map[str(pack_tpl_key)]
        if blob_map and isinstance(params.get("operations"), list):
            hydrated_ops = []
            for op_item in params["operations"]:
                if isinstance(op_item, dict) and "image_key" in op_item:
                    op_copy = dict(op_item)
                    ik = str(op_copy.pop("image_key"))
                    if ik in blob_map:
                        op_copy["image_bytes"] = blob_map[ik]
                    hydrated_ops.append(op_copy)
                else:
                    hydrated_ops.append(op_item)
            params["operations"] = hydrated_ops
        family = detect_office_family(data, filename)
        if family == "excel":
            params.pop("pack_template_bytes", None)
            out_bytes, meta = mutate_xlsx(data, provenance=prov, **params)
            fmt = "xlsx"
        elif family == "word":
            params.pop("pack_template_bytes", None)
            out_bytes, meta = mutate_docx(data, provenance=prov, **params)
            fmt = "docx"
        else:
            out_bytes, meta = mutate_pptx(data, provenance=prov, **params)
            fmt = "pptx"
        return {"ok": True, "data_b64": base64.b64encode(out_bytes).decode("ascii"), "meta": meta, "format": fmt}

    raise ValueError("unknown worker action")


MAX_ERROR_CHARS = 300


def _safe_error_message(exc: Exception) -> str:
    """What went wrong, on one short line and without a traceback (M1). The caller labels it like any other output, so it
    may quote the caller's own file and operations."""
    msg = " ".join(str(exc).split())
    if not (isinstance(exc, ValueError) and msg):  # ours say it all; others mean little without their type
        msg = f"{type(exc).__name__}: {msg}" if msg else type(exc).__name__
    return msg if len(msg) <= MAX_ERROR_CHARS else f"{msg[: MAX_ERROR_CHARS - 1]}…"


def _died(exit_code: int | None, stderr: str) -> str:
    last = next((line.strip() for line in reversed(stderr.splitlines()) if line.strip()), "no error output")
    return f"office processor exceeded resource limits or terminated unexpectedly (exit code {exit_code}: {last[:MAX_ERROR_CHARS]})"


def _run_request_safe(req: dict[str, Any]) -> dict[str, Any]:
    try:
        return _dispatch(req)
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "error": _safe_error_message(exc)}


def _sanitized_worker_env() -> dict[str, str]:
    """Strip ALL Conclave/AWS/DB credentials and bound thread/malloc arenas before spawning a worker (H1, N9)."""
    env: dict[str, str] = {
        "PATH": os.environ.get("PATH", "/usr/bin:/bin"),
        "PYTHONNOUSERSITE": "1",
        "PYTHONDONTWRITEBYTECODE": "1",
        "RAYON_NUM_THREADS": "2",
        "TOKIO_WORKER_THREADS": "2",
        "MALLOC_ARENA_MAX": "2",
        "OMP_NUM_THREADS": "1",
        "CONCLAVE_OFFICE_MAX_INPUT_BYTES": os.environ.get("CONCLAVE_OFFICE_MAX_INPUT_BYTES", "10000000"),
        "CONCLAVE_OFFICE_WORKER_MEM_MB": str(DEFAULT_WORKER_MEM_MB),
        "CONCLAVE_OFFICE_WORKER_CPU_S": str(DEFAULT_WORKER_CPU_S),
        "CONCLAVE_OFFICE_WORKER_FSIZE_MB": str(DEFAULT_WORKER_FSIZE_MB),
    }
    for k in ("LANG", "LC_ALL", "TMPDIR"):
        if k in os.environ:
            env[k] = os.environ[k]
    return env


def _prov_to_dict(prov: DeliverableProvenance | None) -> dict[str, Any] | None:
    if prov is None:
        return None
    return {
        "space_id": prov.space_id,
        "epoch": prov.epoch,
        "task_id": prov.task_id,
        "root_task_id": prov.root_task_id,
        "sources": list(prov.sources),
        "generated_at": prov.generated_at,
    }


@functools.lru_cache(maxsize=1)
def _runtime_bundle_hash() -> str:
    """Deterministic SHA-256 of all Office runtime modules, used to validate pre-baked executor bytecode."""
    here = Path(__file__).resolve().parent
    h = hashlib.sha256()
    for fname in sorted(_OFFICE_MODULES):
        raw = (here / fname).read_bytes()
        h.update(fname.encode("utf-8") + b"\0" + str(len(raw)).encode("ascii") + b"\0" + raw)
    return h.hexdigest()


@functools.lru_cache(maxsize=1)
def _runtime_bundle_b64() -> str:
    """Package `pptx_icons.py`, `pptx_templates.py`, `pptx_builder.py`, `sandbox_helpers.py`, `office.py`, and
    `office_worker.py` in memory for zero-disk execution inside executor sandboxes."""
    here = Path(__file__).resolve().parent
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for fname in _OFFICE_MODULES:
            zf.writestr(fname, (here / fname).read_bytes())
    return base64.b64encode(buf.getvalue()).decode("ascii")


_EXECUTOR_PREBAKED_BOOTSTRAP = (
    "import hashlib,json,os,stat,sys,types\n"
    "d,want,n=sys.argv[1],sys.argv[2],int(sys.argv[3])\n"
    "pkg_d=os.path.join(d,'sandbox_mcp')\n"
    "for p in (d,pkg_d):\n"
    " try:\n"
    "  st=os.lstat(p)\n"
    " except OSError:\n"
    "  sys.exit(77)\n"
    " if not stat.S_ISDIR(st.st_mode) or st.st_uid!=0 or (st.st_mode&0o022):sys.exit(77)\n"
    "order=('pptx_icons.py','pptx_templates.py','pptx_builder.py','pptx_qa.py','pptx_render.py','sandbox_helpers.py','office.py','office_worker.py')\n"
    "mods={}\n"
    "for fn in order:\n"
    " try:\n"
    "  fd=os.open(os.path.join(pkg_d,fn),os.O_RDONLY|getattr(os,'O_NOFOLLOW',0))\n"
    " except OSError:\n"
    "  sys.exit(77)\n"
    " try:\n"
    "  fst=os.fstat(fd)\n"
    "  if not stat.S_ISREG(fst.st_mode) or fst.st_uid!=0 or (fst.st_mode&0o022):sys.exit(77)\n"
    "  with os.fdopen(fd,'rb') as fh:\n"
    "   mods[fn]=fh.read()\n"
    " except OSError:\n"
    "  sys.exit(77)\n"
    "h=hashlib.sha256()\n"
    "for fn in sorted(mods):\n"
    " raw=mods[fn]\n"
    " h.update(fn.encode('utf-8')+b'\\x00'+str(len(raw)).encode('ascii')+b'\\x00'+raw)\n"
    "if h.hexdigest()!=want:sys.exit(77)\n"
    "pkg=types.ModuleType('sandbox_mcp');pkg.__path__=[];sys.modules['sandbox_mcp']=pkg\n"
    "for fn in order:\n"
    " mname='sandbox_mcp.'+fn[:-3]\n"
    " m=types.ModuleType(mname);m.__package__='sandbox_mcp';sys.modules[mname]=m\n"
    " exec(compile(mods[fn],fn,'exec'),m.__dict__)\n"
    "m_wrk=sys.modules['sandbox_mcp.office_worker']\n"
    "chunks=[];got_n=0\n"
    "while got_n<n:\n"
    " p=sys.stdin.buffer.read(n-got_n)\n"
    " if not p:break\n"
    " chunks.append(p);got_n+=len(p)\n"
    "req=json.loads(b''.join(chunks).decode('utf-8'))\n"
    "m_wrk._apply_resource_limits()\n"
    "res=m_wrk._run_request_safe(req)\n"
    "sys.stdout.write(json.dumps(res, default=str)); sys.stdout.flush()"
)


def _office_latch_key(handle: dict[str, Any]) -> str:
    for k in ("pod", "claim", "container", "id", "work"):
        v = handle.get(k)
        if v:
            return f"{k}:{v}"
    return ""


def _set_office_latch(backend: Any, key: str, value: bool) -> None:
    if not key:
        return
    latch_map: dict[str, bool] | None = getattr(backend, "_prebaked_office_latch", None)
    if latch_map is None:
        latch_map = {}
        with contextlib.suppress(AttributeError):
            backend._prebaked_office_latch = latch_map
    if key not in latch_map and len(latch_map) >= _PREBAKED_LATCH_MAX:
        latch_map.pop(next(iter(latch_map)), None)
    latch_map[key] = value


_EXECUTOR_BOOTSTRAP = (
    "import base64, io, json, sys, types, zipfile; "
    "n=int(sys.argv[1]); chunks=[]; got=0\n"
    "while got<n:\n"
    " p=sys.stdin.buffer.read(n-got)\n"
    " if not p:break\n"
    " chunks.append(p); got+=len(p)\n"
    "raw=b''.join(chunks); "
    "env=json.loads(raw.decode('utf-8')); "
    "z=zipfile.ZipFile(io.BytesIO(base64.b64decode(env['code_b64']))); "
    "pkg=types.ModuleType('sandbox_mcp'); pkg.__path__=[]; sys.modules['sandbox_mcp']=pkg; "
    "m_pi=types.ModuleType('sandbox_mcp.pptx_icons'); m_pi.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.pptx_icons']=m_pi; "
    "exec(compile(z.read('pptx_icons.py'), 'pptx_icons.py', 'exec'), m_pi.__dict__); "
    "m_pt=types.ModuleType('sandbox_mcp.pptx_templates'); m_pt.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.pptx_templates']=m_pt; "
    "exec(compile(z.read('pptx_templates.py'), 'pptx_templates.py', 'exec'), m_pt.__dict__); "
    "m_pb=types.ModuleType('sandbox_mcp.pptx_builder'); m_pb.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.pptx_builder']=m_pb; "
    "exec(compile(z.read('pptx_builder.py'), 'pptx_builder.py', 'exec'), m_pb.__dict__); "
    "m_pq=types.ModuleType('sandbox_mcp.pptx_qa'); m_pq.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.pptx_qa']=m_pq; "
    "exec(compile(z.read('pptx_qa.py'), 'pptx_qa.py', 'exec'), m_pq.__dict__); "
    "m_pr=types.ModuleType('sandbox_mcp.pptx_render'); m_pr.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.pptx_render']=m_pr; "
    "exec(compile(z.read('pptx_render.py'), 'pptx_render.py', 'exec'), m_pr.__dict__); "
    "m_sh=types.ModuleType('sandbox_mcp.sandbox_helpers'); m_sh.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.sandbox_helpers']=m_sh; "
    "exec(compile(z.read('sandbox_helpers.py'), 'sandbox_helpers.py', 'exec'), m_sh.__dict__); "
    "m_off=types.ModuleType('sandbox_mcp.office'); m_off.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.office']=m_off; "
    "exec(compile(z.read('office.py'), 'office.py', 'exec'), m_off.__dict__); "
    "m_wrk=types.ModuleType('sandbox_mcp.office_worker'); m_wrk.__package__='sandbox_mcp'; "
    "sys.modules['sandbox_mcp.office_worker']=m_wrk; "
    "exec(compile(z.read('office_worker.py'), 'office_worker.py', 'exec'), m_wrk.__dict__); "
    "m_wrk._apply_resource_limits(); "
    "res=m_wrk._run_request_safe(env['request']); "
    "sys.stdout.write(json.dumps(res, default=str)); sys.stdout.flush()"
)


def _decode_worker_response(stdout_text: str) -> dict[str, Any]:
    try:
        resp = json.loads(stdout_text)
    except Exception as exc:
        raise OfficeWorkerError("office processor returned invalid response") from exc
    if not resp.get("ok"):
        raise OfficeWorkerError(str(resp.get("error") or "office processing failed")[:MAX_ERROR_CHARS])
    if "data_b64" in resp:
        resp["data"] = base64.b64decode(resp.pop("data_b64"))
    return resp


async def run_office_in_executor(
    backend: Any,
    handle: dict[str, Any],
    action: str,
    *,
    data: bytes | None = None,
    params: dict[str, Any] | None = None,
    provenance: DeliverableProvenance | None = None,
    timeout_s: float | None = None,
) -> dict[str, Any]:
    """Execute an Office operation inside the task's isolated executor sandbox (secretless Fargate pod /
    Docker container / unshared local sandbox), passing code + payload strictly over stdin (H1, N9)."""
    payload: dict[str, Any] = {
        "action": action,
        "params": params or {},
        "provenance": _prov_to_dict(provenance),
    }
    if data is not None:
        payload["data_b64"] = base64.b64encode(data).decode("ascii")

    eff_timeout = max(1, int(timeout_s if timeout_s is not None else DEFAULT_WORKER_TIMEOUT_S))
    env_prefix = (
        f"PYTHONSAFEPATH=1 PYTHONNOUSERSITE=1 "
        f"RAYON_NUM_THREADS=2 TOKIO_WORKER_THREADS=2 MALLOC_ARENA_MAX=2 OMP_NUM_THREADS=1 "
        f"CONCLAVE_OFFICE_MAX_INPUT_BYTES={int(os.environ.get('CONCLAVE_OFFICE_MAX_INPUT_BYTES', '10000000'))} "
        f"CONCLAVE_OFFICE_WORKER_MEM_MB={DEFAULT_WORKER_MEM_MB} "
        f"CONCLAVE_OFFICE_WORKER_CPU_S={eff_timeout} "
        f"CONCLAVE_OFFICE_WORKER_FSIZE_MB={DEFAULT_WORKER_FSIZE_MB}"
    )
    # Issue 3: Run isolated (`-I`: implies -E, -P, -s) from read-only `/` so agent-writable `/work`
    # and `HOME=/work` user site-packages can NEVER shadow stdlib/Extend-HQ modules!
    py_exe = shlex.quote(backend.python()) if hasattr(backend, "python") else (
        shlex.quote(sys.executable) if getattr(backend, "name", "") == "local" else "python3"
    )
    prebaked_path = os.environ.get("CONCLAVE_SANDBOX_PREBAKED_DIR", "").strip()
    sbx_key = _office_latch_key(handle)
    latch_map: dict[str, bool] = getattr(backend, "_prebaked_office_latch", None) or {}
    prebaked_ok = latch_map.get(sbx_key) if sbx_key else None
    try_prebaked = (
        bool(prebaked_path)
        and os.environ.get("CONCLAVE_SANDBOX_PREBAKED_DISABLE") != "1"
        and prebaked_ok is not False
    )

    async with _get_semaphore():
        r = None
        if try_prebaked:
            req_json = json.dumps(payload, default=str)
            pb_script = (
                f"cd / && {env_prefix} {py_exe} -I -c {shlex.quote(_EXECUTOR_PREBAKED_BOOTSTRAP)} "
                f"{shlex.quote(prebaked_path)} {shlex.quote(_runtime_bundle_hash())} {len(req_json.encode('utf-8'))}"
            )
            r = await backend.run(handle, pb_script, timeout=eff_timeout, stdin=req_json)
            if r.exit_code == _PREBAKED_MISMATCH_EXIT:
                _set_office_latch(backend, sbx_key, False)
                r = None
            elif prebaked_ok is None and r.exit_code == 0:
                _set_office_latch(backend, sbx_key, True)
        if r is None:
            envelope = json.dumps({"code_b64": _runtime_bundle_b64(), "request": payload}, default=str)
            script = f"cd / && {env_prefix} {py_exe} -I -c {shlex.quote(_EXECUTOR_BOOTSTRAP)} {len(envelope.encode('utf-8'))}"
            r = await backend.run(handle, script, timeout=eff_timeout, stdin=envelope)

    if r.timed_out:
        raise OfficeWorkerError("office processing timed out")
    if r.exit_code != 0:
        raise OfficeWorkerError(_died(r.exit_code, r.stderr or ""))
    return _decode_worker_response(r.stdout)


async def run_office_worker(
    action: str,
    *,
    data: bytes | None = None,
    params: dict[str, Any] | None = None,
    provenance: DeliverableProvenance | None = None,
    timeout_s: float | None = None,
) -> dict[str, Any]:
    """Execute an Office operation inside a disposable, credential-free, resource-capped subprocess."""
    payload: dict[str, Any] = {
        "action": action,
        "params": params or {},
        "provenance": _prov_to_dict(provenance),
    }
    if data is not None:
        payload["data_b64"] = base64.b64encode(data).decode("ascii")
    stdin_bytes = json.dumps(payload, default=str).encode()

    eff_timeout = timeout_s if timeout_s is not None else DEFAULT_WORKER_TIMEOUT_S
    async with _get_semaphore():
        proc = await asyncio.create_subprocess_exec(
            sys.executable,
            "-m",
            "sandbox_mcp.office_worker",
            stdin=asyncio.subprocess.PIPE,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
            env=_sanitized_worker_env(),
        )
        try:
            stdout, stderr = await asyncio.wait_for(proc.communicate(stdin_bytes), timeout=eff_timeout)
        except TimeoutError as exc:
            proc.kill()
            await proc.wait()
            raise OfficeWorkerError("office processing timed out") from exc
        except asyncio.CancelledError:
            proc.kill()
            await proc.wait()
            raise

    if proc.returncode != 0:
        raise OfficeWorkerError(_died(proc.returncode, stderr.decode("utf-8", errors="replace")))
    return _decode_worker_response(stdout.decode("utf-8"))


def main() -> None:
    _apply_resource_limits()
    try:
        raw = sys.stdin.buffer.read()
        req = json.loads(raw.decode("utf-8"))
        res = _run_request_safe(req)
    except Exception as exc:  # noqa: BLE001
        res = {"ok": False, "error": _safe_error_message(exc)}
    sys.stdout.buffer.write(json.dumps(res, default=str).encode("utf-8"))
    sys.stdout.buffer.flush()


if __name__ == "__main__":
    main()
