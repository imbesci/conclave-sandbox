from __future__ import annotations

import base64
import contextlib
import json
import os
import shlex
import sys
from typing import Any

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office_worker.bundle import (
    _EXECUTOR_PREBAKED_BOOTSTRAP,
    _runtime_bundle_b64,
    _runtime_bundle_hash,
)
from sandbox_mcp.office_worker.errors import MAX_ERROR_CHARS, _died
from sandbox_mcp.office_worker.limits import (
    _PREBAKED_LATCH_MAX,
    _PREBAKED_MISMATCH_EXIT,
    DEFAULT_WORKER_FSIZE_MB,
    DEFAULT_WORKER_MEM_MB,
    DEFAULT_WORKER_TIMEOUT_S,
    OfficeWorkerError,
    _get_semaphore,
)
from sandbox_mcp.office_worker.requests import _prov_to_dict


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
    py_exe = (
        shlex.quote(backend.python())
        if hasattr(backend, "python")
        else (shlex.quote(sys.executable) if getattr(backend, "name", "") == "local" else "python3")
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
