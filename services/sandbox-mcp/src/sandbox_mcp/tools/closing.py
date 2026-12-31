from __future__ import annotations

import json

from conclave_mcp_kit import refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.store.store import SandboxStore


def add_closing_tools(server, store: SandboxStore | None, guard, sessions) -> None:
    @server.tool(
        name="reset",
        description=(
            "Start fresh: wipe this conversation's running Python, variables, and working files. "
            "The next step will start in a clean sandbox."
        ),
    )
    async def reset() -> CallToolResult:
        try:
            call = await guard.check("reset")
            had = await sessions.reset(call, reason="reset")
        except PermissionError as exc:
            return refused(exc)
        if had:
            await store.event(
                had.get("sandbox_id"),
                had["session_id"],
                call.claims.task_id,
                "reset",
                {},
                root_task_id=call.claims.root_task,
            )
        return text_result(
            json.dumps(
                {
                    "reset": True,
                    "had_session": bool(had),
                    "message": "Python session cleared; the next step will start fresh.",
                }
            )
        )

    @server.tool(
        name="release",
        description="Shut this conversation's sandbox session down. Unsaved files are lost; snapshot or export first.",
    )
    async def release() -> CallToolResult:
        try:
            call = await guard.check("release")
            had = await sessions.reset(call, reason="release")
        except PermissionError as exc:
            return refused(exc)
        if not had:
            return text_result(json.dumps({"released": False, "reason": "no sandbox"}))
        await store.event(
            had.get("sandbox_id"),
            had["session_id"],
            call.claims.task_id,
            "release",
            {},
            root_task_id=call.claims.root_task,
        )
        return text_result(
            json.dumps(
                {"released": True, "session_id": had["session_id"], "sandbox_id": had.get("sandbox_id")}
            )
        )
