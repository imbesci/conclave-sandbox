"""Sandbox MCP server: a computer for each task tree, with label tracking on everything that comes out.

One sandbox per root task and epoch, created on first use. The sandbox holds no credentials and has no route
to data: data goes in only as artifacts the data servers exported, which this server copies in after checking
they belong to the space and the epoch may read them.

Label rule: a sandbox's label set is the union of every label that went in, from loaded artifacts and from
the task tree's context (anything the agent writes or runs may contain what it has read). Everything that comes
out (command output, file contents, listings, exports, snapshots) carries the whole set, and is reported to
core as a read, so delivery and flow checks see it.
"""

from __future__ import annotations

import asyncio
import base64
import hashlib
import io
import json
import mimetypes
import os
import posixpath
import re
import tarfile
import time
import uuid
import zipfile
import zlib
from typing import Any, Literal

from conclave_contracts import CONCLAVE_META_KEY, ToolResultMeta
from conclave_mcp_kit import (
    ArtifactStore,
    CoreClient,
    Guard,
    build_server,
    labeled_result,
    refused,
    serve,
    text_result,
)
from conclave_mcp_kit.guard import Call
from mcp.types import CallToolResult, TextContent

from .backends import Backend, SandboxPathError, backend_from_env, safe_path
from .deliverables import (
    DeliverableProvenance,
    build_financial_model_xlsx,
    build_ic_memo_pdf,
    build_ic_memo_pptx,
)
from .store import SandboxStore

SERVER = "sandbox"
TEMPLATES = {"python"}
MAX_TIMEOUT = 900

_CREDENTIAL_PATTERNS = [
    re.compile(rb"(?:AKIA|ASIA)[0-9A-Z]{16}"),
    re.compile(rb"-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----"),
]
_JWT_RE = re.compile(rb"eyJ[A-Za-z0-9_-]{8,}\.eyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{12,}")


def _looks_like_jwt(match: bytes) -> bool:
    head = match.split(b".", 1)[0]
    try:
        padded = head + b"=" * (-len(head) % 4)
        obj = json.loads(base64.urlsafe_b64decode(padded))
        return isinstance(obj, dict) and "alg" in obj
    except Exception:  # noqa: BLE001
        return False


def _scan_export(data: bytes, *, extra_regex: str = "") -> str | None:
    """Block credential-like material (and env/platform configured deny regex) from leaving a sandbox."""
    for pat in _CREDENTIAL_PATTERNS:
        if pat.search(data):
            return "export refused: content looks like a credential"
    for m in _JWT_RE.finditer(data):
        if _looks_like_jwt(m.group(0)):
            return "export refused: content looks like a credential"
    for extra in (os.environ.get("CONCLAVE_EXPORT_DENY_REGEX", "").strip(), extra_regex.strip()):
        if not extra:
            continue
        try:
            if re.search(extra.encode(), data):
                return "export refused: content matched blocked export policy"
        except re.error:
            return "export refused: invalid platform export deny policy"
    return None


MAX_SNAPSHOT_MEMBERS = 5_000
MAX_SNAPSHOT_FILE_BYTES = 10_000_000
MAX_SNAPSHOT_TOTAL_BYTES = 50_000_000


def _scan_tar_gz(archive: bytes, *, extra_regex: str = "") -> str | None:
    """Inspect every member inside a snapshot tarball with strict zip-bomb, TarSlip, link, and credential bounds."""
    blocked, _, _ = _inspect_tar_gz(archive, extra_regex=extra_regex)
    return blocked


def _inspect_tar_gz(archive: bytes, *, extra_regex: str = "") -> tuple[str | None, str, int]:
    """Scan every member of a snapshot tarball AND return a deterministic content SHA-256 + uncompressed byte count."""
    file_digests: list[tuple[str, int, str]] = []
    total_bytes = 0
    try:
        with tarfile.open(fileobj=io.BytesIO(archive), mode="r:gz") as tf:
            count = 0
            for member in tf:
                count += 1
                if count > MAX_SNAPSHOT_MEMBERS:
                    return "export refused: snapshot contains too many files", "", 0
                if member.issym() or member.islnk() or member.isdev() or member.isfifo():
                    return "export refused: snapshot contains unsupported link or device member", "", 0
                norm = posixpath.normpath(member.name)
                if member.name.startswith("/") or norm == ".." or norm.startswith("../"):
                    return "export refused: snapshot contains unsafe path", "", 0
                # Scan member names and PAX headers for embedded credentials.
                meta_blob = member.name.encode("utf-8", errors="ignore")
                if member.pax_headers:
                    meta_blob += b"\n" + "\n".join(
                        f"{k}={v}" for k, v in member.pax_headers.items()
                    ).encode("utf-8", errors="ignore")
                blocked_meta = _scan_export(meta_blob, extra_regex=extra_regex)
                if blocked_meta:
                    return blocked_meta, "", 0
                if not member.isfile():
                    continue
                if member.size > MAX_SNAPSHOT_FILE_BYTES:
                    return "export refused: snapshot member exceeds size limit", "", 0
                remaining = MAX_SNAPSHOT_TOTAL_BYTES - total_bytes
                if remaining < 0:
                    return "export refused: snapshot exceeds decompressed size limit", "", 0
                f = tf.extractfile(member)
                if f is None:
                    continue
                cap = min(MAX_SNAPSHOT_FILE_BYTES, remaining)
                chunk = f.read(cap + 1)
                if len(chunk) > cap:
                    return "export refused: snapshot exceeds decompressed size limit", "", 0
                total_bytes += len(chunk)
                blocked = _scan_export(chunk, extra_regex=extra_regex)
                if blocked:
                    return blocked, "", 0
                file_digests.append((norm, len(chunk), hashlib.sha256(chunk).hexdigest()))
    except (tarfile.TarError, zlib.error, EOFError, OSError):
        return "export refused: unreadable snapshot archive", "", 0
    h = hashlib.sha256()
    for name, sz, fh in sorted(file_digests):
        h.update(f"{name}\0{sz}\0{fh}\n".encode("utf-8", errors="surrogateescape"))
    return None, "sha256:" + h.hexdigest(), total_bytes


def _scan_zip_xml(archive: bytes, *, extra_regex: str = "") -> str | None:
    """Scan decompressed entries of an OOXML (.xlsx/.pptx) deliverable against credential & deny patterns."""
    try:
        with zipfile.ZipFile(io.BytesIO(archive), mode="r") as zf:
            total = 0
            for info in zf.infolist():
                if info.file_size > MAX_SNAPSHOT_FILE_BYTES:
                    return "export refused: deliverable entry exceeds size limit"
                total += info.file_size
                if total > MAX_SNAPSHOT_TOTAL_BYTES:
                    return "export refused: deliverable exceeds decompressed size limit"
                data = zf.read(info.filename)
                blocked = _scan_export(data, extra_regex=extra_regex)
                if blocked:
                    return blocked
    except (zipfile.BadZipFile, zlib.error, OSError):
        return "export refused: unreadable deliverable archive"
    return None


def _cmd_digest(command: str) -> str:
    return "sha256:" + hashlib.sha256(command.encode()).hexdigest()[:16]


def _name(path: str, name: str | None) -> str:
    base = name or posixpath.basename(path) or "output"
    return re.sub(r"[^A-Za-z0-9._-]", "_", base)[:120]


def create(core: CoreClient | None = None, backend: Backend | None = None, store: SandboxStore | None = None,
           artifacts: ArtifactStore | None = None, jwks: dict | None = None):
    core = core or CoreClient(SERVER)
    backend = backend or backend_from_env()
    store = store or SandboxStore()
    artifacts = artifacts or ArtifactStore()
    guard = Guard(SERVER, core)
    server = build_server(
        SERVER,
        "A Linux sandbox with Python for this task. It has no network and no credentials. Load data with "
        "load_data(artifact_id) from an export, run code with python or exec, and hand results back with export. "
        "Everything that comes out carries the labels of everything that went in.",
        jwks=jwks,
    )

    async def sandbox_for(call: Call, template: str = "python") -> dict:
        root, epoch = call.claims.root_task, call.claims.epoch
        row = await store.active(root, epoch)
        if row and row["handle"]:
            return row
        row, created = await store.claim(root, call.claims.space, epoch, template, backend.name)
        if created:
            try:
                handle = await backend.create(row["sandbox_id"], template)
            except Exception:
                await store.release(row["sandbox_id"])
                raise
            await store.set_handle(row["sandbox_id"], handle)
            row["handle"] = handle
        return row

    async def taint(call: Call, sb: dict, extra: list[int] | None = None) -> list[int]:
        """Whatever the agent sends in may hold anything its task tree has read."""
        context = await core.label_set(call.claims.task_id)
        return await store.add_labels(sb["sandbox_id"], sorted(set(context) | set(extra or [])))

    async def out(
        call: Call,
        sb: dict,
        labels: list[int],
        payload: dict,
        artifact_ids: list[str] | None = None,
        *,
        object_ref: str = "derived",
        evidence: dict[str, Any] | None = None,
    ) -> CallToolResult:
        return await labeled_result(
            call,
            core,
            SERVER,
            [],
            extra_label_ids=labels,
            artifact_ids=artifact_ids,
            payload=[{"sandbox_id": sb["sandbox_id"], **payload}],
            extra_object_ref=object_ref,
            extra_evidence=evidence,
        )

    async def start(tool: str) -> tuple[Call, dict]:
        call = await guard.check(tool)
        return call, await sandbox_for(call)

    async def loadable(call: Call, artifact_id: str) -> dict | None:
        """An artifact can go in only if it belongs to this space, meets private-room epoch bounds, and is readable."""
        try:
            art = await core.artifact(artifact_id, task_id=call.claims.task_id)
        except Exception:  # noqa: BLE001 - missing and forbidden look the same
            return None
        if art["space_id"] != call.claims.space or not set(art["label_ids"]) <= set(call.permitted):
            return None
        return art

    @server.tool(name="acquire", description="Start (or return) this task's sandbox. Optionally restore a snapshot artifact.")
    async def acquire(template: str = "python", restore_artifact_id: str | None = None) -> CallToolResult:
        try:
            call = await guard.check("acquire")
        except PermissionError as exc:
            return refused(exc)
        if template not in TEMPLATES:
            return text_result(f"unknown template; choose one of {sorted(TEMPLATES)}", is_error=True)
        sb = await sandbox_for(call, template)
        labels = list(sb["label_ids"])
        if restore_artifact_id:
            art = await loadable(call, restore_artifact_id)
            if not art:
                return text_result("that artifact isn't available here", is_error=True)
            data = await artifacts.get(art["uri"])
            await backend.put_file(sb["handle"], ".conclave/restore.tgz", data)
            r = await backend.extract_tar(sb["handle"], ".conclave/restore.tgz")
            if r.exit_code != 0:
                return text_result(f"restore failed: {r.stderr[:300]}", is_error=True)
            labels = await taint(call, sb, art["label_ids"])
        await store.event(sb["sandbox_id"], call.claims.task_id, "acquire", {"template": template, "restore": restore_artifact_id})
        return await out(call, sb, labels, {"template": sb["template"], "backend": sb["backend"]})

    @server.tool(name="load_data", description="Copy an exported artifact into the sandbox (default path: data/<name>).")
    async def load_data(artifact_id: str, path: str | None = None) -> CallToolResult:
        try:
            call, sb = await start("load_data")
            art = await loadable(call, artifact_id)
            if not art:
                return text_result("that artifact isn't available here", is_error=True)
            dest = safe_path(path or f"data/{art['name']}")
            data = await artifacts.get(art["uri"])
            await backend.put_file(sb["handle"], dest, data)
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        labels = await taint(call, sb, art["label_ids"])
        await store.event(sb["sandbox_id"], call.claims.task_id, "load_data", {"artifact_id": artifact_id, "path": dest, "bytes": len(data)})
        return await out(call, sb, labels, {"path": dest, "bytes": len(data), "kind": art["kind"]})

    @server.tool(
        name="exec",
        description="Run a shell command in the work folder. background=true starts it and returns a job_id for job_status.",
    )
    async def exec_(command: str, timeout: int = 120, background: bool = False) -> CallToolResult:
        try:
            call, sb = await start("exec")
        except PermissionError as exc:
            return refused(exc)
        labels = await taint(call, sb)
        timeout = max(1, min(timeout, MAX_TIMEOUT))
        t0 = time.monotonic()
        if background:
            job_id = f"job_{uuid.uuid4().hex[:10]}"
            await backend.start_job(sb["handle"], job_id, command)
            await store.event(sb["sandbox_id"], call.claims.task_id, "exec",
                              {"command_sha256": _cmd_digest(command), "command_bytes": len(command), "job_id": job_id})
            return await out(call, sb, labels, {"job_id": job_id, "state": "running"})
        r = await backend.run(sb["handle"], command, timeout)
        await store.event(sb["sandbox_id"], call.claims.task_id, "exec",
                          {"command_sha256": _cmd_digest(command), "command_bytes": len(command),
                           "exit_code": r.exit_code, "seconds": round(time.monotonic() - t0, 2)})
        return await out(call, sb, labels, r.clipped())

    @server.tool(name="python", description="Run Python code (pandas, numpy, duckdb and matplotlib are installed). Save files to keep them.")
    async def python(code: str, timeout: int = 120) -> CallToolResult:
        try:
            call, sb = await start("python")
        except PermissionError as exc:
            return refused(exc)
        labels = await taint(call, sb)
        cell_ts = int(time.time() * 1000)
        cell = f".conclave/cells/{cell_ts}.py"
        cell_ref = f"cell-{cell_ts}"
        await backend.put_file(sb["handle"], cell, code.encode())
        t0 = time.monotonic()
        r = await backend.run(sb["handle"], f"python3 {cell}", max(1, min(timeout, MAX_TIMEOUT)))
        clipped = r.clipped()
        await store.event(
            sb["sandbox_id"],
            call.claims.task_id,
            "python",
            {"cell": cell, "lines": code.count("\n") + 1, "exit_code": r.exit_code, "seconds": round(time.monotonic() - t0, 2)},
        )
        # Gather loaded input files so Click-to-Verify Citation Drawer displays the Python cell + its inputs!
        try:
            raw_files = await backend.list_files(sb["handle"], ".")
            inputs = [
                p
                for item in raw_files
                for p in (item.get("path") if isinstance(item, dict) else str(item),)
                if p and not p.startswith(".conclave/")
            ][:20]
        except Exception:  # noqa: BLE001
            inputs = []
        # M12: Redact any credentials or deny-regex hits before persisting python cell evidence in read_log!
        rt_cfg = await core.runtime_config(max_age=2.0)
        extra_rx = str(rt_cfg.get("export_deny_regex") or "")

        def _redact_evidence_text(raw_s: str, limit: int) -> str:
            snippet = raw_s[:limit]
            if not snippet:
                return ""
            if _scan_export(snippet.encode("utf-8", errors="replace"), extra_regex=extra_rx):
                return "[REDACTED: blocked by credential or export deny policy]"
            return snippet

        ev = {
            "kind": "sandbox_cell",
            "title": f"Python cell ({cell_ref})",
            "cell": cell,
            "code": _redact_evidence_text(code, 8000),
            "inputs": inputs,
            "stdout": _redact_evidence_text(clipped["stdout"], 4000),
            "stderr": _redact_evidence_text(clipped["stderr"], 1500),
            "exit_code": r.exit_code,
        }
        return await out(call, sb, labels, {"cell_ref": cell_ref, **clipped}, object_ref=cell_ref, evidence=ev)

    @server.tool(name="job_status", description="State, exit code and the end of the log for a background job.")
    async def job_status(job_id: str) -> CallToolResult:
        try:
            call, sb = await start("job_status")
            if not re.fullmatch(r"job_[0-9a-f]{10}", job_id):
                return text_result("unknown job", is_error=True)
            status = await backend.job_status(sb["handle"], job_id)
        except PermissionError as exc:
            return refused(exc)
        except FileNotFoundError:
            return text_result("unknown job", is_error=True)
        return await out(call, sb, list(sb["label_ids"]), {"job_id": job_id, **status})

    @server.tool(name="write_file", description="Write a text file in the work folder.")
    async def write_file(path: str, content: str) -> CallToolResult:
        try:
            call, sb = await start("write_file")
            dest = safe_path(path)
            labels = await taint(call, sb)
            await backend.put_file(sb["handle"], dest, content.encode())
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        await store.event(sb["sandbox_id"], call.claims.task_id, "write_file", {"path": dest, "bytes": len(content)})
        return await out(call, sb, labels, {"path": dest, "bytes": len(content.encode())})

    @server.tool(name="read_file", description="Read a text file from the work folder (up to 200 KB).")
    async def read_file(path: str) -> CallToolResult:
        try:
            call, sb = await start("read_file")
            data = await backend.get_file(sb["handle"], safe_path(path), max_bytes=200_000)
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)
        try:
            text = data.decode()
        except UnicodeDecodeError:
            return text_result("binary file; export it instead", is_error=True)
        return await out(call, sb, list(sb["label_ids"]), {"path": path, "content": text})

    @server.tool(name="list_files", description="List files in the work folder (three levels deep).")
    async def list_files(path: str = ".") -> CallToolResult:
        try:
            call, sb = await start("list_files")
            files = await backend.list_files(sb["handle"], safe_path(path))
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)
        return await out(call, sb, list(sb["label_ids"]), {"files": files})

    @server.tool(name="export", description="Save a file from the sandbox as an artifact the space can see. Returns its artifact id.")
    async def export(path: str, name: str | None = None) -> CallToolResult:
        try:
            call, sb = await start("export")
            src = safe_path(path)
            data = await backend.get_file(sb["handle"], src)
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)
        rt_cfg = await core.runtime_config(max_age=2.0)
        blocked = await asyncio.to_thread(
            _scan_export, data, extra_regex=str(rt_cfg.get("export_deny_regex") or "")
        )
        if blocked:
            return text_result(blocked, is_error=True)
        labels = await taint(call, sb)
        fname = _name(src, name)
        content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
        # Server-side content-bound declarative approval gate (prevents TOCTOU overwrite & direct bypasses).
        gate = await core.check_tool_approval(
            call.claims.task_id,
            "sandbox.export",
            {"path": src, "name": fname, "bytes": len(data), "content_sha256": content_sha256},
        )
        gstatus = gate.get("status")
        if gstatus == "approval_required" and gate.get("approval_id"):
            meta = ToolResultMeta(
                label_ids=labels,
                server=SERVER,
                epoch=call.claims.epoch,
                task_id=call.claims.task_id,
                status="approval_required",
                approval_id=gate["approval_id"],
            )
            return CallToolResult(
                content=[
                    TextContent(
                        type="text",
                        text=json.dumps({"status": "approval_required", "approval_id": gate["approval_id"]}),
                    )
                ],
                isError=False,
                _meta={CONCLAVE_META_KEY: meta.model_dump()},
            )
        if gstatus in ("declined", "blocked"):
            return text_result(str(gate.get("reason") or "export declined by approval policy"), is_error=True)
        if gstatus not in ("ok", "approved"):
            return text_result("export refused: unexpected approval gate state", is_error=True)
        uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
        kind = (mimetypes.guess_type(fname)[0] or "application/octet-stream").split("/")[-1]
        artifact_id = await core.create_artifact(
            space_id=call.claims.space, epoch=call.claims.epoch, task_id=call.claims.task_id,
            label_ids=labels, uri=uri, kind=kind, name=fname, size_bytes=len(data),
        )
        await store.event(sb["sandbox_id"], call.claims.task_id, "export", {"path": src, "artifact_id": artifact_id, "bytes": len(data)})
        return await out(call, sb, labels, {"artifact_id": artifact_id, "name": fname, "bytes": len(data)}, artifact_ids=[artifact_id])

    @server.tool(name="snapshot", description="Save the whole work folder as an artifact, to restore later with acquire.")
    async def snapshot() -> CallToolResult:
        try:
            call, sb = await start("snapshot")
        except PermissionError as exc:
            return refused(exc)
        r = await backend.run(
            sb["handle"],
            "mkdir -p .conclave && rm -f .conclave/snapshot.tar .conclave/snapshot.tar.gz .conclave/snapshot.tgz "
            "&& tar cf .conclave/snapshot.tar --exclude=./.conclave . "
            "&& gzip -n .conclave/snapshot.tar "
            "&& mv .conclave/snapshot.tar.gz .conclave/snapshot.tgz",
            timeout=300,
        )
        if r.exit_code != 0:
            return text_result(f"snapshot failed: {r.stderr[:300]}", is_error=True)
        try:
            data = await backend.get_file(sb["handle"], ".conclave/snapshot.tgz")
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)
        rt_cfg = await core.runtime_config(max_age=2.0)
        blocked, content_sha256, content_bytes = await asyncio.to_thread(
            _inspect_tar_gz, data, extra_regex=str(rt_cfg.get("export_deny_regex") or "")
        )
        if blocked:
            return text_result(blocked, is_error=True)
        labels = await taint(call, sb)
        # Server-side content-bound declarative approval gate on sandbox.snapshot (H3).
        # Digest is computed canonically over sorted file contents so approvals match across wall-clock seconds.
        gate = await core.check_tool_approval(
            call.claims.task_id,
            "sandbox.snapshot",
            {"name": "snapshot.tgz", "bytes": content_bytes, "content_sha256": content_sha256},
        )
        gstatus = gate.get("status")
        if gstatus == "approval_required" and gate.get("approval_id"):
            meta = ToolResultMeta(
                label_ids=labels,
                server=SERVER,
                epoch=call.claims.epoch,
                task_id=call.claims.task_id,
                status="approval_required",
                approval_id=gate["approval_id"],
            )
            return CallToolResult(
                content=[
                    TextContent(
                        type="text",
                        text=json.dumps({"status": "approval_required", "approval_id": gate["approval_id"]}),
                    )
                ],
                isError=False,
                _meta={CONCLAVE_META_KEY: meta.model_dump()},
            )
        if gstatus in ("declined", "blocked"):
            return text_result(str(gate.get("reason") or "snapshot declined by approval policy"), is_error=True)
        if gstatus not in ("ok", "approved"):
            return text_result("snapshot refused: unexpected approval gate state", is_error=True)
        uri = await artifacts.put(call.claims.space, call.claims.epoch, "snapshot.tgz", data)
        artifact_id = await core.create_artifact(
            space_id=call.claims.space, epoch=call.claims.epoch, task_id=call.claims.task_id,
            label_ids=labels, uri=uri, kind="snapshot", name="snapshot.tgz", size_bytes=len(data),
        )
        await store.event(sb["sandbox_id"], call.claims.task_id, "snapshot", {"artifact_id": artifact_id, "bytes": len(data)})
        return await out(call, sb, labels, {"artifact_id": artifact_id, "bytes": len(data)}, artifact_ids=[artifact_id])

    @server.tool(
        name="render_deliverable",
        description=(
            "Generate a board-ready deliverable (.xlsx financial model with live Excel formulas, .pptx IC memo deck, "
            "or .pdf IC memo) carrying embedded Conclave provenance metadata & watermarks, and export it as an artifact."
        ),
    )
    async def render_deliverable(
        format: Literal["xlsx", "pptx", "pdf"],
        title: str,
        subtitle: str = "",
        template: Literal["financial_model", "ic_memo"] = "financial_model",
        sections: list[dict[str, Any]] | None = None,
        tables: list[dict[str, Any]] | None = None,
        assumptions: list[dict[str, Any]] | None = None,
        filename: str | None = None,
    ) -> CallToolResult:
        try:
            call, sb = await start("render_deliverable")
        except PermissionError as exc:
            return refused(exc)
        fmt = format.lower().strip()
        if fmt not in ("xlsx", "pptx", "pdf"):
            return text_result("unsupported deliverable format; choose xlsx, pptx, or pdf", is_error=True)

        # M11: Scan unencoded raw deliverable inputs BEFORE rendering so XML escaping (&amp;) or PDF line-wrapping
        # can never evade credential or export_deny_regex checks!
        rt_cfg = await core.runtime_config(max_age=2.0)
        extra_rx = str(rt_cfg.get("export_deny_regex") or "")
        raw_input_blob = json.dumps(
            {
                "title": title,
                "subtitle": subtitle,
                "sections": sections or [],
                "tables": tables or [],
                "assumptions": assumptions or [],
            },
            default=str,
        ).encode("utf-8", errors="replace")
        raw_blocked = await asyncio.to_thread(_scan_export, raw_input_blob, extra_regex=extra_rx)
        if raw_blocked:
            return text_result(raw_blocked, is_error=True)

        # Pull authoritative cited sources from core so provenance metadata cannot be forged.
        cited: list[str] = []
        if hasattr(core, "task_sources"):
            try:
                src_rows = await core.task_sources(call.claims.root_task)
                cited = [
                    f"{r['server']}:{r['object_ref']}"
                    for r in src_rows
                    if r.get("object_ref") and not str(r["object_ref"]).startswith("deliverable:")
                ]
            except Exception:  # noqa: BLE001
                cited = []
        prov = DeliverableProvenance(
            space_id=call.claims.space,
            epoch=call.claims.epoch,
            task_id=call.claims.task_id,
            root_task_id=call.claims.root_task,
            sources=cited,
        )

        if fmt == "xlsx":
            data = await asyncio.to_thread(
                build_financial_model_xlsx,
                title=title,
                subtitle=subtitle,
                tables=tables,
                assumptions=assumptions,
                provenance=prov,
            )
            default_name = f"{_name(title.lower().replace(' ', '-'), None)}.xlsx"
            kind = "xlsx"
        elif fmt == "pptx":
            data = await asyncio.to_thread(
                build_ic_memo_pptx,
                title=title,
                subtitle=subtitle,
                sections=sections,
                tables=tables,
                provenance=prov,
            )
            default_name = f"{_name(title.lower().replace(' ', '-'), None)}.pptx"
            kind = "pptx"
        else:
            data = await asyncio.to_thread(
                build_ic_memo_pdf,
                title=title,
                subtitle=subtitle,
                sections=sections,
                tables=tables,
                provenance=prov,
            )
            default_name = f"{_name(title.lower().replace(' ', '-'), None)}.pdf"
            kind = "pdf"

        fname = _name(filename or default_name, None)
        if not fname.lower().endswith(f".{fmt}"):
            fname = f"{fname}.{fmt}"

        blocked = await asyncio.to_thread(
            _scan_zip_xml if fmt in ("xlsx", "pptx") else _scan_export,
            data,
            extra_regex=extra_rx,
        )
        if blocked:
            return text_result(blocked, is_error=True)

        labels = await taint(call, sb)
        content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
        gate = await core.check_tool_approval(
            call.claims.task_id,
            "sandbox.render_deliverable",
            {"name": fname, "format": fmt, "template": template, "bytes": len(data), "content_sha256": content_sha256},
        )
        gstatus = gate.get("status")
        if gstatus == "approval_required" and gate.get("approval_id"):
            meta = ToolResultMeta(
                label_ids=labels,
                server=SERVER,
                epoch=call.claims.epoch,
                task_id=call.claims.task_id,
                status="approval_required",
                approval_id=gate["approval_id"],
            )
            return CallToolResult(
                content=[
                    TextContent(
                        type="text",
                        text=json.dumps({"status": "approval_required", "approval_id": gate["approval_id"]}),
                    )
                ],
                isError=False,
                _meta={CONCLAVE_META_KEY: meta.model_dump()},
            )
        if gstatus in ("declined", "blocked"):
            return text_result(str(gate.get("reason") or "deliverable declined by approval policy"), is_error=True)
        if gstatus not in ("ok", "approved"):
            return text_result("deliverable refused: unexpected approval gate state", is_error=True)

        # Save a copy in /work/deliverables and upload to ArtifactStore.
        await backend.put_file(sb["handle"], safe_path(f"deliverables/{fname}"), data)
        uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
        artifact_id = await core.create_artifact(
            space_id=call.claims.space,
            epoch=call.claims.epoch,
            task_id=call.claims.task_id,
            label_ids=labels,
            uri=uri,
            kind=kind,
            name=fname,
            size_bytes=len(data),
        )
        await store.event(
            sb["sandbox_id"],
            call.claims.task_id,
            "render_deliverable",
            {"artifact_id": artifact_id, "name": fname, "format": fmt, "template": template, "bytes": len(data)},
        )
        ev = {
            "kind": "sandbox_cell",
            "title": f"Deliverable {fname} ({fmt.upper()})",
            "template": template,
            "format": fmt,
            "artifact_id": artifact_id,
            "watermark": prov.watermark,
            "inputs": cited,
            "code": f"# Conclave Deliverable Generator ({template} -> {fname})\n# Embedded watermark: {prov.watermark}",
            "stdout": f"Generated {fname} ({len(data)} bytes, sha256={content_sha256[:23]}…)",
            "exit_code": 0,
        }
        return await out(
            call,
            sb,
            labels,
            {
                "artifact_id": artifact_id,
                "name": fname,
                "format": fmt,
                "bytes": len(data),
                "watermark": prov.watermark,
                "content_sha256": content_sha256,
            },
            artifact_ids=[artifact_id],
            object_ref=f"deliverable:{fname}",
            evidence=ev,
        )

    @server.tool(name="release", description="Shut the sandbox down. Unsaved files are lost; snapshot or export first.")
    async def release() -> CallToolResult:
        try:
            call = await guard.check("release")
        except PermissionError as exc:
            return refused(exc)
        sb = await store.active(call.claims.root_task, call.claims.epoch)
        if not sb:
            return text_result(json.dumps({"released": False, "reason": "no sandbox"}))
        await backend.destroy(sb["handle"])
        await store.release(sb["sandbox_id"])
        await store.event(sb["sandbox_id"], call.claims.task_id, "release", {})
        return text_result(json.dumps({"released": True, "sandbox_id": sb["sandbox_id"]}))

    return server


def main() -> None:
    serve(create(), 8301)
