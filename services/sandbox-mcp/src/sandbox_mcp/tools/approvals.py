from __future__ import annotations

import json
from typing import Any

from conclave_contracts import CONCLAVE_META_KEY, ToolResultMeta
from conclave_mcp_kit import CoreClient, text_result
from conclave_mcp_kit.guard import Call
from mcp.types import CallToolResult, TextContent

from sandbox_mcp.settings import SERVER
from sandbox_mcp.tools.results import labeled_error


async def _check_gate(
    core: CoreClient | None,
    call: Call,
    tool_name: str,
    gate_args: dict[str, Any],
    labels: list[int],
    *,
    action_label: str,
    labeled_err: bool = False,
) -> CallToolResult | None:
    """Enforce a declarative approval gate; return None when approved/ok, or the refusal/park result."""
    gate = await core.check_tool_approval(call.claims.task_id, tool_name, gate_args)
    gstatus = gate.get("status")
    if gstatus == "approval_required" and gate.get("approval_id"):
        return _approval_required_result(call, labels, gate["approval_id"])
    if gstatus in ("declined", "blocked"):
        msg = str(gate.get("reason") or f"{action_label} declined by approval policy")
        return (
            await labeled_error(core, call, labels, msg) if labeled_err else text_result(msg, is_error=True)
        )
    if gstatus not in ("ok", "approved"):
        msg = f"{action_label} refused: unexpected approval gate state"
        return (
            await labeled_error(core, call, labels, msg) if labeled_err else text_result(msg, is_error=True)
        )
    return None


def _approval_required_result(call: Call, labels: list[int], approval_id: str) -> CallToolResult:
    meta = ToolResultMeta(
        label_ids=sorted(set(labels)),
        server=SERVER,
        epoch=call.claims.epoch,
        task_id=call.claims.task_id,
        status="approval_required",
        approval_id=approval_id,
    )
    return CallToolResult(
        content=[
            TextContent(
                type="text",
                text=json.dumps({"status": "approval_required", "approval_id": approval_id}),
            )
        ],
        isError=False,
        _meta={CONCLAVE_META_KEY: meta.model_dump()},
    )
