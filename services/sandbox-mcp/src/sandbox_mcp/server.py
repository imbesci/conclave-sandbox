"""Sandbox MCP server: one persistent Python session per conversation, with label tracking on everything that comes out.

One session per chat, room thread, background run, or subagent, backed by a clean sandbox on demand. The sandbox holds no
credentials and has no route to data: data goes in only as artifacts the data servers exported, which this server copies
in after checking they belong to the space and the epoch may read them.

Label rule: a session's label set is the union of every label that ever entered it, across every question and across
idle pause/restore cycles. Everything that comes out carries the whole set and is synced to core's read log for the
calling task tree before any output or artifact is returned.
"""

from __future__ import annotations

import asyncio
import contextlib
import os
from contextlib import asynccontextmanager

import uvicorn
from conclave_mcp_kit import ArtifactStore, CoreClient, Guard, build_server
from conclave_mcp_kit.server import http_app as kit_http_app
from conclave_mcp_kit.stores import connect_sync

from sandbox_mcp.backends import Backend, backend_from_env
from sandbox_mcp.config import Limits
from sandbox_mcp.office_worker.limits import disable_process_dumpable
from sandbox_mcp.sessions.manager import SessionManager
from sandbox_mcp.settings import SERVER
from sandbox_mcp.snapshots.store import SnapshotStore
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.closing import add_closing_tools
from sandbox_mcp.tools.creating import add_creating_tools
from sandbox_mcp.tools.deliverables import add_deliverables_tools
from sandbox_mcp.tools.editing import add_editing_tools
from sandbox_mcp.tools.exporting import add_exporting_tools
from sandbox_mcp.tools.files import add_files_tools
from sandbox_mcp.tools.inspecting import add_inspecting_tools
from sandbox_mcp.tools.loading import add_loading_tools
from sandbox_mcp.tools.running import add_running_tools
from sandbox_mcp.tools.sessions import add_sessions_tools
from sandbox_mcp.tools.slide_packs import add_slide_packs_tools


def create(
    core: CoreClient | None = None,
    backend: Backend | None = None,
    store: SandboxStore | None = None,
    artifacts: ArtifactStore | None = None,
    snapshots: SnapshotStore | None = None,
    limits: Limits | None = None,
    jwks: dict | None = None,
):
    core = core or CoreClient(SERVER)
    backend = backend or backend_from_env()
    store = store or SandboxStore()
    artifacts = artifacts or ArtifactStore()
    snapshots = snapshots or SnapshotStore()
    sessions = SessionManager(core, backend, store, snapshots, limits=limits)
    guard = Guard(SERVER, core)
    export_audit_sem = asyncio.Semaphore(
        max(1, int(os.environ.get("CONCLAVE_EXPORT_AUDIT_CONCURRENCY", "1")))
    )
    server = build_server(
        SERVER,
        "A persistent Linux sandbox with Python for this conversation (chat or room thread). Variables, imports, "
        "and files survive between steps and across follow-up questions; working files are saved incrementally after "
        "every mutating step and during long steps so they restore automatically if the sandbox stops, crashes, or is "
        "evicted. No network and no credentials. Load data with load_data(artifact_id), run code with python or exec, "
        "start fresh with reset, and hand results back with export. Everything that comes out carries the labels of "
        "everything that ever entered the session.",
        jwks=jwks,
        ready=lambda: connect_sync(store.url).close(),
    )
    server._sessions = sessions
    _task_created_cache: dict[str, str] = {}
    _mem_source_snapshots: dict[tuple[str, str], list[str]] = {}
    add_sessions_tools(server, core, backend, store, artifacts, guard, sessions)
    add_loading_tools(server, core, backend, store, artifacts, guard, sessions)
    add_running_tools(server, core, backend, store, guard, sessions)
    add_files_tools(server, core, backend, store, guard, sessions)
    add_exporting_tools(server, core, backend, store, artifacts, export_audit_sem, guard, sessions)
    add_slide_packs_tools(server, core, backend, artifacts, guard, sessions)
    add_inspecting_tools(server, core, backend, store, artifacts, guard, sessions)
    add_creating_tools(
        server, core, backend, store, artifacts, _mem_source_snapshots, _task_created_cache, guard, sessions
    )
    add_editing_tools(
        server, core, backend, store, artifacts, _mem_source_snapshots, _task_created_cache, guard, sessions
    )
    add_deliverables_tools(
        server, core, backend, store, artifacts, _mem_source_snapshots, _task_created_cache, guard, sessions
    )
    add_closing_tools(server, store, guard, sessions)
    return server


def http_app(server, *, upkeep: bool = True):
    """Wrap the Streamable HTTP app so periodic clean-up and warm-pool refill run with the server."""
    app = kit_http_app(server)
    mgr: SessionManager | None = getattr(server, "_sessions", None)
    if not upkeep or mgr is None:
        return app
    inner = app.router.lifespan_context

    @asynccontextmanager
    async def lifespan(starlette_app):
        async with inner(starlette_app) as state:
            hb_task = asyncio.create_task(mgr.heartbeat_loop())
            upkeep_task = asyncio.create_task(mgr.upkeep_loop())
            try:
                yield state
            finally:
                for task in (hb_task, upkeep_task):
                    task.cancel()
                for task in (hb_task, upkeep_task):
                    with contextlib.suppress(asyncio.CancelledError):
                        await task
                await mgr.shutdown()

    app.router.lifespan_context = lifespan
    return app


def main() -> None:
    disable_process_dumpable()
    uvicorn.run(
        http_app(create()),
        host=os.environ.get("HOST", "127.0.0.1"),
        port=int(os.environ.get("PORT", "8301")),
        log_config=None,
    )
