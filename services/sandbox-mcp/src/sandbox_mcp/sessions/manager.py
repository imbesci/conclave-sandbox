from __future__ import annotations

import asyncio
import contextlib
import logging
import os
import socket
import uuid
from collections.abc import Awaitable, Callable

from conclave_mcp_kit import CoreClient
from conclave_mcp_kit.guard import Call

from sandbox_mcp.backends import Backend
from sandbox_mcp.config import Limits
from sandbox_mcp.sessions.copying import WorkspaceCopying
from sandbox_mcp.sessions.health import SandboxHealth
from sandbox_mcp.sessions.inputs import SessionInputs
from sandbox_mcp.sessions.leasing import Leasing
from sandbox_mcp.sessions.periodic_saves import PeriodicSaves
from sandbox_mcp.sessions.python_cells import PythonCells
from sandbox_mcp.sessions.python_worker import PythonWorker
from sandbox_mcp.sessions.restoring import WorkspaceRestoring
from sandbox_mcp.sessions.saving import WorkspaceSaving
from sandbox_mcp.sessions.starting import SandboxStarting
from sandbox_mcp.sessions.stopping import SessionStopping
from sandbox_mcp.sessions.upkeep import Upkeep
from sandbox_mcp.sessions.use_reports import UseReports
from sandbox_mcp.snapshots.store import SnapshotStore
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.worker import Worker

log = logging.getLogger("conclave.sandbox.sessions")


class SessionManager(
    SandboxHealth,
    UseReports,
    Leasing,
    SandboxStarting,
    WorkspaceRestoring,
    PythonWorker,
    WorkspaceSaving,
    PeriodicSaves,
    SessionInputs,
    WorkspaceCopying,
    PythonCells,
    SessionStopping,
    Upkeep,
):
    def __init__(
        self,
        core: CoreClient,
        backend: Backend,
        store: SandboxStore,
        snapshots: SnapshotStore,
        limits: Limits | None = None,
    ) -> None:
        self.core = core
        self.backend = backend
        self.store = store
        self.snapshots = snapshots
        self.limits = limits or Limits()
        self.worker = Worker(backend)
        self.holder = f"{socket.gethostname()}:{os.getpid()}:{uuid.uuid4().hex[:8]}"
        self._before_commit_hook: Callable[[str, int, str], Awaitable[None]] | None = None
        self._health_retry_delay: float = 0.2
        self._healthy_at: dict[str, float] = {}
        self._task_scope_key: dict[str, str] = {}
        self._refill_task: asyncio.Task | None = None

    def _remember_task_scope(self, task_id: str, scope_key: str) -> None:
        if len(self._task_scope_key) >= 2048:
            self._task_scope_key.clear()
        self._task_scope_key[task_id] = scope_key

    async def shutdown(self) -> None:
        """Cancel background warm-pool refill and close the persistent DB pool."""
        if self._refill_task is not None and not self._refill_task.done():
            self._refill_task.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await self._refill_task
        self._refill_task = None
        with contextlib.suppress(Exception):
            await self.store.close()

    @staticmethod
    def _scope_ref(sess: dict) -> dict:
        """What core needs to say whether a session still belongs to something."""
        return {
            "space_id": sess["space_id"],
            "epoch": sess["epoch"],
            "thread_root_id": sess.get("thread_root_id"),
            "root_task_id": sess.get("root_task_id"),
            "background": bool(sess.get("background")),
            "session_kind": sess["session_kind"],
            "owner_task_id": sess.get("owner_task_id"),
        }

    async def _lifecycle(
        self,
        sess: dict,
        event: str,
        *,
        call: Call | None = None,
        sandbox_id: str | None = None,
        parent_session_id: str | None = None,
        detail: dict | None = None,
    ) -> None:
        """Record that something happened to a session or its sandbox, here and in core's audit trail. Ids and counts only.

        It is written here first. If core can't be told now, the clean-up tells it later, and neither ever breaks the step
        the event belongs to. Without a ``call``, the event is on the account of the task that used the session last."""
        if call:
            task_id, root_task_id = call.claims.task_id, call.claims.root_task
        else:
            task_id = str(sess.get("last_task_id") or sess.get("owner_task_id") or sess["root_task_id"])
            root_task_id = str(sess.get("last_root_task_id") or sess["root_task_id"])
        record = {
            "task_id": task_id,
            "session_id": sess["session_id"],
            "session_kind": sess["session_kind"],
            "event_kind": event,
            "sandbox_id": sandbox_id,
            "parent_session_id": parent_session_id or sess.get("parent_session_id"),
            "detail": detail or {},
        }
        event_id = None
        try:
            event_id, record["occurred_at"] = await self.store.event(
                sandbox_id,
                sess["session_id"],
                task_id,
                event,
                record["detail"],
                root_task_id=root_task_id,
                session_kind=record["session_kind"],
                parent_session_id=record["parent_session_id"],
                report_to_core=True,
            )
        except Exception as exc:
            log.error("%s of session %s was not logged: %s", event, sess["session_id"], exc)
        await self._report_now(record, event_id)
