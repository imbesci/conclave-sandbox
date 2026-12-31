from __future__ import annotations

import asyncio
import hashlib
import mimetypes
import posixpath
import threading
import time

from conclave_mcp_kit import ArtifactStore, CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend, SandboxPathError, safe_user_path
from sandbox_mcp.export_checks.archive_audit import _audit_exported_archive
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.export_checks.file_kinds import _is_compressed_or_tar_bytes, _is_zip_bytes
from sandbox_mcp.export_checks.limits import (
    _ARCHIVE_EXPORT_EXTS,
    _DISALLOWED_BINARY_EXCEL_EXTS,
    _EXPORT_AUDIT_TIMEOUT_SECONDS,
    _EXPORT_MAX_ENTRIES,
    _EXPORT_MAX_ENTRY_BYTES,
    _EXPORT_MAX_RATIO,
    _EXPORT_MAX_TOTAL_BYTES,
    _OLE2_MAGIC,
    _OOXML_EXPORT_EXTS,
)
from sandbox_mcp.export_checks.payload_scan import _scan_payload
from sandbox_mcp.export_checks.workspace_archives import _inspect_tar_gz
from sandbox_mcp.office.audit.flat_odf import looks_like_flat_odf_bytes
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.approvals import _check_gate
from sandbox_mcp.tools.loading import _name
from sandbox_mcp.tools.results import out


def add_exporting_tools(
    server,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    artifacts: ArtifactStore | None,
    export_audit_sem,
    guard,
    sessions,
) -> None:
    @server.tool(
        name="export",
        description="Save a file from the sandbox as an artifact the space can see. Returns its artifact id.",
    )
    async def export(path: str, name: str | None = None) -> CallToolResult:
        try:
            call = await guard.check("export")
            async with sessions.use(call, "export") as held:
                src = safe_user_path(path)
                data = await backend.get_file(held.handle, src)
                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                fname = _name(src, name)
                ext_check = posixpath.splitext(fname.rstrip(". "))[1].lower()
                is_ooxml_ext = ext_check in _OOXML_EXPORT_EXTS
                is_tar_ext = ext_check in (".tar", ".tgz")

                def _run_export_audit(cancel_ev: threading.Event) -> str | None:
                    deadline = time.monotonic() + _EXPORT_AUDIT_TIMEOUT_SECONDS
                    try:
                        is_archive_payload = (
                            _is_zip_bytes(data)
                            or looks_like_flat_odf_bytes(data)
                            or _is_compressed_or_tar_bytes(data)
                            or ext_check in _ARCHIVE_EXPORT_EXTS
                        )
                        if is_ooxml_ext or is_archive_payload:
                            blk = _scan_payload(
                                data,
                                extra_regex=extra_rx,
                                max_entries=_EXPORT_MAX_ENTRIES,
                                max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
                                max_total_bytes=_EXPORT_MAX_TOTAL_BYTES,
                                max_ratio=_EXPORT_MAX_RATIO,
                                deadline=deadline,
                                cancel_event=cancel_ev,
                            )
                        else:
                            blk = _scan_payload(
                                data, extra_regex=extra_rx, deadline=deadline, cancel_event=cancel_ev
                            )
                        if blk:
                            return blk
                        if ext_check in _DISALLOWED_BINARY_EXCEL_EXTS or data.startswith(_OLE2_MAGIC):
                            return (
                                f"workbook export blocked: binary/legacy Office ({ext_check or 'OLE2'}) exports are "
                                "not supported; save and export as .xlsx/.docx/.pptx instead"
                            )
                        if is_ooxml_ext or is_archive_payload:
                            return _audit_exported_archive(
                                data,
                                is_ooxml_ext,
                                expect_tar=is_tar_ext,
                                deadline=deadline,
                                cancel_event=cancel_ev,
                            )
                        return None
                    except TimeoutError as exc:
                        return f"workbook export blocked: {exc}"

                await export_audit_sem.acquire()
                cancel_ev = threading.Event()
                audit_fut = asyncio.ensure_future(_run_in_fresh_thread(_run_export_audit, cancel_ev))
                audit_fut.add_done_callback(lambda _f: export_audit_sem.release())
                try:
                    audit_err = await asyncio.shield(audit_fut)
                except asyncio.CancelledError:
                    cancel_ev.set()
                    raise
                if audit_err:
                    return text_result(audit_err, is_error=True)
                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
                gated = await _check_gate(
                    core,
                    call,
                    "sandbox.export",
                    {"path": src, "name": fname, "bytes": len(data), "content_sha256": content_sha256},
                    labels,
                    action_label="export",
                )
                if gated is not None:
                    return gated
                uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
                _EXT_KINDS = {
                    ".pptx": "pptx",
                    ".potx": "pptx",
                    ".docx": "docx",
                    ".xlsx": "xlsx",
                    ".pdf": "pdf",
                    ".csv": "csv",
                    ".md": "markdown",
                    ".html": "html",
                    ".svg": "svg",
                    ".png": "png",
                    ".jpg": "jpeg",
                    ".jpeg": "jpeg",
                }
                ext = posixpath.splitext(fname)[1].lower()
                kind = (
                    _EXT_KINDS.get(ext)
                    or (mimetypes.guess_type(fname)[0] or "application/octet-stream").split("/")[-1]
                )
                render_mode = (
                    kind
                    if kind
                    in ("pptx", "docx", "xlsx", "pdf", "csv", "markdown", "html", "svg", "png", "jpeg")
                    else None
                )
                artifact_id = await core.create_artifact(
                    space_id=call.claims.space,
                    epoch=call.claims.epoch,
                    task_id=call.claims.task_id,
                    label_ids=labels,
                    uri=uri,
                    kind=kind,
                    name=fname,
                    size_bytes=len(data),
                    render_mode=render_mode,
                    revise_same_name=True,
                )
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "export",
                    {"path": src, "artifact_id": artifact_id, "bytes": len(data)},
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    core,
                    call,
                    held,
                    labels,
                    {"artifact_id": artifact_id, "name": fname, "bytes": len(data)},
                    artifact_ids=[artifact_id],
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="snapshot",
        description="Save the whole work folder as an artifact, to restore later with acquire.",
    )
    async def snapshot() -> CallToolResult:
        try:
            call = await guard.check("snapshot")
            async with sessions.use(call, "snapshot") as held:
                r = await backend.run(
                    held.handle,
                    "mkdir -p .conclave && rm -f .conclave/snapshot.tar .conclave/snapshot.tar.gz .conclave/snapshot.tgz "
                    "&& tar cf .conclave/snapshot.tar --exclude=./.conclave . "
                    "&& gzip -n .conclave/snapshot.tar "
                    "&& mv .conclave/snapshot.tar.gz .conclave/snapshot.tgz",
                    timeout=300,
                )
                if r.exit_code != 0:
                    return text_result(f"snapshot failed: {r.stderr[:300]}", is_error=True)
                data = await backend.get_file(held.handle, ".conclave/snapshot.tgz")
                rt_cfg = await core.runtime_config(max_age=2.0)

                def _run_snap_audit(cancel_ev: threading.Event) -> tuple[str | None, str, int]:
                    dl = time.monotonic() + _EXPORT_AUDIT_TIMEOUT_SECONDS
                    try:
                        return _inspect_tar_gz(
                            data,
                            extra_regex=str(rt_cfg.get("export_deny_regex") or ""),
                            deadline=dl,
                            cancel_event=cancel_ev,
                        )
                    except TimeoutError:
                        return "export refused: snapshot audit timed out", "", 0

                await export_audit_sem.acquire()
                snap_cancel = threading.Event()
                snap_fut = asyncio.ensure_future(_run_in_fresh_thread(_run_snap_audit, snap_cancel))
                snap_fut.add_done_callback(lambda _f: export_audit_sem.release())
                try:
                    blocked, content_sha256, content_bytes = await asyncio.shield(snap_fut)
                except asyncio.CancelledError:
                    snap_cancel.set()
                    raise
                if blocked:
                    return text_result(blocked, is_error=True)
                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                gated = await _check_gate(
                    core,
                    call,
                    "sandbox.snapshot",
                    {"name": "snapshot.tgz", "bytes": content_bytes, "content_sha256": content_sha256},
                    labels,
                    action_label="snapshot",
                )
                if gated is not None:
                    return gated
                uri = await artifacts.put(call.claims.space, call.claims.epoch, "snapshot.tgz", data)
                artifact_id = await core.create_artifact(
                    space_id=call.claims.space,
                    epoch=call.claims.epoch,
                    task_id=call.claims.task_id,
                    label_ids=labels,
                    uri=uri,
                    kind="snapshot",
                    name="snapshot.tgz",
                    size_bytes=len(data),
                )
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "snapshot",
                    {"artifact_id": artifact_id, "bytes": len(data)},
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    core,
                    call,
                    held,
                    labels,
                    {"artifact_id": artifact_id, "bytes": len(data)},
                    artifact_ids=[artifact_id],
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)
