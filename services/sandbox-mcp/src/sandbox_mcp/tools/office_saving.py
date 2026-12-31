from __future__ import annotations

import hashlib
from typing import Any

import httpx
from mcp.types import CallToolResult

from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.export_checks.payload_scan import ExportScan, scan_zip
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.tools.approvals import _check_gate
from sandbox_mcp.tools.office_run import MadeFile, OfficeRun, ToolStoppedError
from sandbox_mcp.tools.results import _redact_evidence_text, _save_refused, out


async def _record_office_event(
    run: OfficeRun,
    made: MadeFile,
    tool_name: str,
    event_detail: dict[str, Any],
    call,
    held,
    data,
    fmt,
    new_artifact_id: str | None,
) -> None:
    await run.services.store.event(
        held.sandbox_id,
        held.session_id,
        call.claims.task_id,
        tool_name,
        {
            **event_detail,
            "artifact_id": new_artifact_id,
            "format": fmt,
            "bytes": len(data),
            "sources": made.cited[:50],
        },
        root_task_id=call.claims.root_task,
    )


async def _finalize_office_output(
    run: OfficeRun,
    made: MadeFile,
    *,
    tool_name: str,
    action_label: str,
    dest: str,
    fname: str,
    gate_args: dict[str, Any],
    export_artifact: bool,
    artifact_title: str | None,
    parent_artifact_id: str | None,
    event_detail: dict[str, Any],
    ev_title: str,
    ev_code: str,
    ev_stdout_prefix: str,
    ev_inputs_prefix: list[str] | None,
    ev_extra: dict[str, Any] | None,
    payload_extra: dict[str, Any],
    object_ref: str,
    pre_scanned: bool = True,
) -> CallToolResult:
    """Ask for approval, save the file in the workspace and the room, and answer with its evidence."""
    core, call, held = run.core, run.call, run.held
    data, fmt = made.data, made.fmt
    if not pre_scanned:
        await _refuse_blocked_content(run, made)
    if export_artifact and parent_artifact_id is not None:
        try:
            await core.artifact(parent_artifact_id, task_id=call.claims.task_id, to_revise=True)
        except httpx.HTTPStatusError as exc:
            return await _save_refused(core, call, run.labels, exc)

    content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
    gated = await _check_gate(
        core,
        call,
        f"sandbox.{tool_name}",
        {**gate_args, "bytes": len(data), "content_sha256": content_sha256},
        run.labels,
        action_label=action_label,
        labeled_err=True,
    )
    if gated is not None:
        return gated

    await run.services.backend.put_file(held.handle, dest, data)
    save_report = await run.services.sessions.save_workspace(held, interim=False, own_paths={dest})
    new_artifact_id: str | None = None
    if export_artifact:
        new_artifact_id = await _save_in_room(
            run, made, fname, content_sha256, artifact_title, parent_artifact_id
        )
    await _record_office_event(run, made, tool_name, event_detail, call, held, data, fmt, new_artifact_id)
    extra_rx = run.extra_rx
    evidence: dict[str, Any] = {
        "kind": "sandbox_cell",
        "title": _redact_evidence_text(ev_title, 200, extra_rx),
        **(ev_extra or {}),
        "format": fmt,
        "artifact_id": new_artifact_id,
        "watermark": _redact_evidence_text(made.prov.watermark, 500, extra_rx),
        "inputs": [
            _redact_evidence_text(c, 200, extra_rx) for c in [*(ev_inputs_prefix or []), *made.cited][:20]
        ],
        "code": _redact_evidence_text(ev_code, 500, extra_rx),
        "stdout": _redact_evidence_text(
            f"{ev_stdout_prefix} ({len(data)} bytes, sha256={content_sha256[:23]}…)", 500, extra_rx
        ),
        "exit_code": 0,
    }
    payload: dict[str, Any] = {
        **payload_extra,
        "name": fname,
        "format": fmt,
        "bytes": len(data),
        "content_sha256": content_sha256,
        "watermark": made.prov.watermark,
        "sources": made.cited,
    }
    if new_artifact_id:
        payload["artifact_id"] = new_artifact_id
    return await out(
        core,
        call,
        held,
        run.labels,
        payload,
        artifact_ids=[new_artifact_id] if export_artifact else None,
        object_ref=object_ref,
        evidence=evidence,
        save=save_report,
    )


async def _refuse_blocked_content(run: OfficeRun, made: MadeFile) -> None:
    if made.fmt in ("docx", "xlsx", "pptx"):
        blocked = await _run_in_fresh_thread(scan_zip, made.data, ExportScan(extra_regex=run.extra_rx))
    else:
        blocked = await _run_in_fresh_thread(_scan_export_normalized, made.data, extra_regex=run.extra_rx)
    if blocked:
        raise await run.refusal(blocked)


async def _save_in_room(
    run: OfficeRun,
    made: MadeFile,
    fname: str,
    content_sha256: str,
    title: str | None,
    parent_artifact_id: str | None,
) -> str:
    claims = run.call.claims
    uri = await run.services.artifacts.put(claims.space, claims.epoch, fname, made.data)
    create_kw: dict[str, Any] = {
        "space_id": claims.space,
        "epoch": claims.epoch,
        "task_id": claims.task_id,
        "label_ids": run.labels,
        "uri": uri,
        "kind": made.fmt,
        "name": fname,
        "size_bytes": len(made.data),
        "content_sha256": content_sha256,
        "render_mode": made.fmt,
        "revise_same_name": True,
    }
    if title is not None:
        create_kw["title"] = title
    if parent_artifact_id is not None:
        create_kw["parent_artifact_id"] = parent_artifact_id
    try:
        return await run.core.create_artifact(**create_kw)
    except httpx.HTTPStatusError as exc:
        raise ToolStoppedError(await _save_refused(run.core, run.call, run.labels, exc)) from exc
