from __future__ import annotations

import json
from typing import Any

import httpx
from conclave_contracts import CONCLAVE_META_KEY, ToolResultMeta
from conclave_mcp_kit import CoreClient, labeled_result
from conclave_mcp_kit.guard import Call
from mcp.types import CallToolResult, TextContent

from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.sessions.models import SaveReport, SessionLease
from sandbox_mcp.settings import SERVER


async def out(
    core: CoreClient | None,
    call: Call,
    held: SessionLease,
    labels: list[int],
    payload: dict,
    artifact_ids: list[str] | None = None,
    *,
    object_ref: str = "derived",
    evidence: dict[str, Any] | None = None,
    notice: str | None = None,
    save: SaveReport | None = None,
) -> CallToolResult:
    note = held.notice if notice is None else notice
    body: dict[str, Any] = {"session_id": held.session_id, "sandbox_id": held.sandbox_id, **payload}
    if note:
        body["notice"] = note
    if save is not None:
        body.update(save.as_payload())
    synced = getattr(held, "synced_labels", None)
    if evidence is None and object_ref == "derived" and synced is not None and set(labels) <= synced:
        meta = ToolResultMeta(
            label_ids=sorted(set(labels)),
            server=SERVER,
            epoch=call.claims.epoch,
            task_id=call.claims.task_id,
            artifact_ids=artifact_ids or [],
        )
        return CallToolResult(
            content=[TextContent(type="text", text=json.dumps({"items": [body]}, default=str))],
            _meta={CONCLAVE_META_KEY: meta.model_dump()},
        )
    return await labeled_result(
        call,
        core,
        SERVER,
        [],
        extra_label_ids=labels,
        artifact_ids=artifact_ids,
        payload=[body],
        extra_object_ref=object_ref,
        extra_evidence=evidence,
    )


async def labeled_error(
    core: CoreClient | None,
    call: Call,
    labels: list[int],
    message: str,
    *,
    object_ref: str = "office:error",
) -> CallToolResult:
    """Record labels on core and return an error carrying `_meta.conclave` labels so failures never leak
    document structure unlabeled (M1)."""
    unique_labels = sorted(set(labels))
    if unique_labels:
        await core.record_reads(
            call.claims.task_id,
            SERVER,
            [{"label_id": lid, "object_ref": object_ref} for lid in unique_labels],
        )
    meta = ToolResultMeta(
        label_ids=unique_labels,
        server=SERVER,
        epoch=call.claims.epoch,
        task_id=call.claims.task_id,
    )
    return CallToolResult(
        content=[TextContent(type="text", text=message)],
        isError=True,
        _meta={CONCLAVE_META_KEY: meta.model_dump()},
    )


def _redact_evidence_text(raw_s: str, limit: int, extra_rx: str) -> str:
    snippet = raw_s[:limit]
    if not snippet:
        return ""
    if _scan_export_normalized(snippet.encode("utf-8", errors="replace"), extra_regex=extra_rx):
        return "[REDACTED: blocked by credential or export deny policy]"
    return snippet


async def loadable(core: CoreClient | None, call: Call, artifact_id: str) -> dict | None:
    """An artifact can go in only if it belongs to this space, meets private-room epoch bounds, and is readable."""
    try:
        art = await core.artifact(artifact_id, task_id=call.claims.task_id)
    except Exception:
        return None
    if art["space_id"] != call.claims.space or not set(art["label_ids"]) <= set(call.permitted):
        return None
    return art


async def _save_refused(
    core: CoreClient | None, call: Call, labels: list[int], exc: httpx.HTTPStatusError
) -> CallToolResult:
    """Core's own words when a newer version of the file was saved: they say which one to use now. Raises anything else."""
    try:
        detail = exc.response.json()["detail"]
        message = detail["message"] if exc.response.status_code == 409 else None
    except (ValueError, KeyError, TypeError):
        message = None
    if not isinstance(message, str):
        raise exc
    return await labeled_error(core, call, labels, message)
