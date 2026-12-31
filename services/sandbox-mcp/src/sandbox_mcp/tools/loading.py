from __future__ import annotations

import posixpath
import re

from conclave_mcp_kit import ArtifactStore, CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend, SandboxPathError, safe_user_path
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.sessions.settings import MAX_SEED_PATHS
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.results import loadable, out


def _name(path: str, name: str | None) -> str:
    base = name or posixpath.basename(path) or "output"
    return re.sub(r"[^A-Za-z0-9._-]", "_", base)[:120]


async def _load_data(
    artifact_id: str,
    path: str | None,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    artifacts: ArtifactStore | None,
    guard,
    sessions,
) -> CallToolResult:
    try:
        call = await guard.check("load_data")
        async with sessions.use(call, "load_data") as held:
            art = await loadable(core, call, artifact_id)
            if not art:
                return text_result("that artifact isn't available here", is_error=True)
            dest = safe_user_path(path or f"data/{art['name']}")
            uri = str(art.get("uri") or "")
            if (not uri or uri.startswith("inline://")) and art.get("inline_content") is not None:
                data = str(art["inline_content"]).encode("utf-8")
            else:
                data = await artifacts.get(uri)
            await sessions.taint(call, held, art["label_ids"])
            await sessions.record_input(held, artifact_id, str(art["name"]), dest, list(art["label_ids"]))
            await backend.put_file(held.handle, dest, data)
            save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
            labels = await sessions.sync_reads(call, held)
            await store.event(
                held.sandbox_id,
                held.session_id,
                call.claims.task_id,
                "load_data",
                {
                    "artifact_id": artifact_id,
                    "path": dest,
                    "bytes": len(data),
                    "save_state": save_report.state,
                },
                root_task_id=call.claims.root_task,
            )
            return await out(
                core,
                call,
                held,
                labels,
                {"path": dest, "bytes": len(data), "kind": art["kind"]},
                save=save_report,
            )
    except (PermissionError, SandboxPathError) as exc:
        return refused(exc)
    except SessionBusy as exc:
        return text_result(str(exc), is_error=True)


async def _seed_from_parent(
    paths: list[str], core: CoreClient | None, store: SandboxStore | None, guard, sessions
) -> CallToolResult:
    try:
        call = await guard.check("seed_from_parent")
        async with sessions.use(call, "seed_from_parent") as held:
            got = await sessions.seed_from_parent(call, held, paths)
            await store.event(
                held.sandbox_id,
                held.session_id,
                call.claims.task_id,
                "seed_from_parent",
                {"paths": [f["path"] for f in got["files"]], "save_state": got["save"].state},
                root_task_id=call.claims.root_task,
            )
            return await out(
                core,
                call,
                held,
                got["labels"],
                {"files": got["files"], "seed_seq": got["seed_seq"]},
                save=got["save"],
            )
    except (PermissionError, SandboxPathError) as exc:
        return refused(exc)
    except (SessionBusy, FileNotFoundError, ValueError, RuntimeError) as exc:
        return text_result(str(exc), is_error=True)


async def _copy_from_subagent(
    subagent: str,
    paths: list[str],
    into: str,
    core: CoreClient | None,
    store: SandboxStore | None,
    guard,
    sessions,
) -> CallToolResult:
    try:
        call = await guard.check("copy_from_subagent")
        async with sessions.use(call, "copy_from_subagent") as held:
            got = await sessions.copy_from_subagent(call, held, subagent.strip(), paths, into)
            await store.event(
                held.sandbox_id,
                held.session_id,
                call.claims.task_id,
                "copy_from_subagent",
                {
                    "subagent": subagent,
                    "paths": [f["path"] for f in got["files"]],
                    "save_state": got["save"].state,
                },
                root_task_id=call.claims.root_task,
            )
            return await out(core, call, held, got["labels"], {"files": got["files"]}, save=got["save"])
    except (PermissionError, SandboxPathError) as exc:
        return refused(exc)
    except (SessionBusy, FileNotFoundError, ValueError, RuntimeError) as exc:
        return text_result(str(exc), is_error=True)


def add_loading_tools(
    server,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    artifacts: ArtifactStore | None,
    guard,
    sessions,
) -> None:
    @server.tool(
        name="load_data",
        description="Copy an artifact, such as an uploaded room file or a data export, into the sandbox to work on it in Python (default path: data/<name>).",
    )
    async def load_data(artifact_id: str, path: str | None = None) -> CallToolResult:
        return await _load_data(artifact_id, path, core, backend, store, artifacts, guard, sessions)

    @server.tool(
        name="seed_from_parent",
        description=(
            "For a subagent: copy named files from your lead's working folder into your own, at the same paths, as they "
            "were last saved. You work in a sandbox of your own and don't see your lead's files or variables otherwise. "
            f"Up to {MAX_SEED_PATHS} files at once. Your copies are yours to change; your lead's stay as they are."
        ),
    )
    async def seed_from_parent(paths: list[str]) -> CallToolResult:
        return await _seed_from_parent(paths, core, store, guard, sessions)

    @server.tool(
        name="copy_from_subagent",
        description=(
            "For a lead: copy named files out of a subagent's working folder into your own, as they were last saved. "
            "`subagent` is the id in the status of its `delegate` result, and works until your answer is finished, also "
            f"for a subagent that ran out of turns. Up to {MAX_SEED_PATHS} files at once, placed under `into`."
        ),
    )
    async def copy_from_subagent(
        subagent: str, paths: list[str], into: str = "from_subagent"
    ) -> CallToolResult:
        return await _copy_from_subagent(subagent, paths, into, core, store, guard, sessions)
