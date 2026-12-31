from __future__ import annotations

from typing import Any

from conclave_mcp_kit import ArtifactStore, CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.sessions.models import SaveReport
from sandbox_mcp.settings import TEMPLATES
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.results import loadable, out


def add_sessions_tools(
    server,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    artifacts: ArtifactStore | None,
    guard,
    sessions,
) -> None:
    @server.tool(
        name="acquire",
        description="Start (or return) this conversation's sandbox session. Optionally restore a snapshot artifact.",
    )
    async def acquire(template: str = "python", restore_artifact_id: str | None = None) -> CallToolResult:
        try:
            call = await guard.check("acquire")
        except PermissionError as exc:
            return refused(exc)
        if template not in TEMPLATES:
            return text_result(f"unknown template; choose one of {sorted(TEMPLATES)}", is_error=True)
        try:
            async with sessions.use(call, "acquire", template=template) as held:
                save_report: SaveReport | None = None
                if restore_artifact_id:
                    art = await loadable(core, call, restore_artifact_id)
                    if not art:
                        return text_result("that artifact isn't available here", is_error=True)
                    data = await artifacts.get(art["uri"])
                    await sessions.taint(call, held, art["label_ids"])
                    await sessions.record_input(
                        held,
                        restore_artifact_id,
                        str(art["name"]),
                        ".conclave/restore.tgz",
                        list(art["label_ids"]),
                    )
                    await backend.put_file(held.handle, ".conclave/restore.tgz", data)
                    r = await backend.extract_tar(held.handle, ".conclave/restore.tgz")
                    if r.exit_code != 0:
                        return text_result(f"restore failed: {r.stderr[:300]}", is_error=True)
                    save_report = await sessions.save_workspace(held, interim=False)
                labels = await sessions.sync_reads(call, held)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "acquire",
                    {"template": template, "restore": restore_artifact_id},
                    root_task_id=call.claims.root_task,
                )
                acq_payload: dict[str, Any] = {
                    "template": held.sandbox["template"],
                    "backend": held.sandbox["backend"],
                    "state": held.session["state"],
                    "cells": int(held.session.get("cells") or 0),
                    "variables": list(held.session.get("variables") or []),
                    "save_state": str(held.session.get("save_state") or "none"),
                    "save_seq": int(held.session.get("save_seq") or 0),
                }
                if held.session.get("unsaved_files"):
                    acq_payload["unsaved_files"] = list(held.session["unsaved_files"])
                return await out(core, call, held, labels, acq_payload, save=save_report)
        except PermissionError as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
