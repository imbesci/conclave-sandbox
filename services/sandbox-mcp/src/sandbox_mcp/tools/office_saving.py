from __future__ import annotations

import hashlib
from typing import Any

import httpx
from conclave_mcp_kit import ArtifactStore, CoreClient
from conclave_mcp_kit.guard import Call
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.export_checks.zip_scan import _scan_zip_xml
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.approvals import _check_gate
from sandbox_mcp.tools.provenance import _provenance_for
from sandbox_mcp.tools.results import _redact_evidence_text, _save_refused, labeled_error, out


async def _finalize_office_output(
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    artifacts: ArtifactStore | None,
    _mem_source_snapshots,
    sessions,
    call: Call,
    held: SessionLease,
    labels: list[int],
    *,
    tool_name: str,
    action_label: str,
    data: bytes,
    fmt: str,
    dest: str,
    fname: str,
    extra_rx: str,
    created_iso: str,
    prov: DeliverableProvenance,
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
    cited: list[str] | None = None,
    pre_scanned: bool = False,
) -> CallToolResult:
    if not pre_scanned:
        scanner = _scan_zip_xml if fmt in ("docx", "xlsx", "pptx") else _scan_export_normalized
        blocked = await _run_in_fresh_thread(scanner, data, extra_regex=extra_rx)
        if blocked:
            return await labeled_error(core, call, labels, blocked)

    if export_artifact and parent_artifact_id is not None:
        try:
            await core.artifact(parent_artifact_id, task_id=call.claims.task_id, to_revise=True)
        except httpx.HTTPStatusError as exc:
            return await _save_refused(core, call, labels, exc)

    content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
    gated = await _check_gate(
        core,
        call,
        f"sandbox.{tool_name}",
        {**gate_args, "bytes": len(data), "content_sha256": content_sha256},
        labels,
        action_label=action_label,
        labeled_err=True,
    )
    if gated is not None:
        return gated

    if cited is None:
        _, cited = await _provenance_for(
            core, store, _mem_source_snapshots, call, created_iso=created_iso, include_sources=True
        )
    await backend.put_file(held.handle, dest, data)
    save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
    artifact_ids: list[str] = []
    new_artifact_id: str | None = None
    if export_artifact:
        uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
        create_kw: dict[str, Any] = {
            "space_id": call.claims.space,
            "epoch": call.claims.epoch,
            "task_id": call.claims.task_id,
            "label_ids": labels,
            "uri": uri,
            "kind": fmt,
            "name": fname,
            "size_bytes": len(data),
            "content_sha256": content_sha256,
            "render_mode": fmt,
            "revise_same_name": True,
        }
        if artifact_title is not None:
            create_kw["title"] = artifact_title
        if parent_artifact_id is not None:
            create_kw["parent_artifact_id"] = parent_artifact_id
        try:
            new_artifact_id = await core.create_artifact(**create_kw)
        except httpx.HTTPStatusError as exc:
            return await _save_refused(core, call, labels, exc)
        artifact_ids.append(new_artifact_id)
    await store.event(
        held.sandbox_id,
        held.session_id,
        call.claims.task_id,
        tool_name,
        {
            **event_detail,
            "artifact_id": new_artifact_id,
            "format": fmt,
            "bytes": len(data),
            "sources": cited[:50],
        },
        root_task_id=call.claims.root_task,
    )
    ev_inputs = [*(ev_inputs_prefix or []), *cited][:20]
    ev: dict[str, Any] = {
        "kind": "sandbox_cell",
        "title": _redact_evidence_text(ev_title, 200, extra_rx),
        **(ev_extra or {}),
        "format": fmt,
        "artifact_id": new_artifact_id,
        "watermark": _redact_evidence_text(prov.watermark, 500, extra_rx),
        "inputs": [_redact_evidence_text(c, 200, extra_rx) for c in ev_inputs],
        "code": _redact_evidence_text(ev_code, 500, extra_rx),
        "stdout": _redact_evidence_text(
            f"{ev_stdout_prefix} ({len(data)} bytes, sha256={content_sha256[:23]}…)", 500, extra_rx
        ),
        "exit_code": 0,
    }
    payload_out: dict[str, Any] = {
        **payload_extra,
        "name": fname,
        "format": fmt,
        "bytes": len(data),
        "content_sha256": content_sha256,
        "watermark": prov.watermark,
        "sources": cited,
    }
    if new_artifact_id:
        payload_out["artifact_id"] = new_artifact_id
    return await out(
        core,
        call,
        held,
        labels,
        payload_out,
        artifact_ids=artifact_ids or None,
        object_ref=object_ref,
        evidence=ev,
        save=save_report,
    )
