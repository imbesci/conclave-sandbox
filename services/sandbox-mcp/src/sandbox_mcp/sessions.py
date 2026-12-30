"""One session per conversation, background run or subagent, apart from the sandbox it happens to be running in.

A session outlives questions and outlives sandboxes: changed files in ``/work`` are saved incrementally after every
mutating step and periodically during long steps as content-addressed blobs with an atomic manifest switch. Whenever a
sandbox is gone for any reason (idle pause, crash, kill, pod eviction, node loss, or replica takeover), the next call
starts a clean sandbox (preferring the warm pool), restores the latest committed manifest, and tells the agent that
files are back while Python variables were lost.

Every label and loaded input that ever enters a session accumulates on the session record and is synced to core's
``read_log`` for every later task tree that touches the session BEFORE any output or artifact is returned.
"""

from __future__ import annotations

import asyncio
import contextlib
import json
import logging
import os
import posixpath
import re
import secrets
import shlex
import socket
import time
import uuid
from collections.abc import AsyncIterator, Awaitable, Callable
from contextlib import asynccontextmanager
from dataclasses import dataclass, field
from datetime import UTC, datetime
from typing import TypeVar

import httpx
from conclave_mcp_kit import CoreClient
from conclave_mcp_kit.guard import Call

from .backends import Backend, ExecHandshakeError, safe_user_path
from .backends.base import SMALL_FILE_BYTES
from .config import Limits
from .snapshots import SnapshotMissing, SnapshotStore, digest, new_blob_nonce
from .store import HOLDS_SANDBOX, OPEN, LiveWorker, SandboxStore
from .worker import (
    GRACE,
    Worker,
    WorkerBusy,
    WorkerCut,
    WorkerEnded,
    WorkerGone,
    WorkerUnreachable,
    WorkerWorkspaceLost,
)

log = logging.getLogger("conclave.sandbox.sessions")
SERVER = "sandbox"
MAX_SEED_PATHS = 50
AUDIT_SECONDS = 5.0
#: At most this long in each clean-up round for the events that core doesn't have yet.
AUDIT_ROUND_SECONDS = 30.0
_S3_CONCURRENCY = 16
SHA256 = re.compile(r"[0-9a-f]{64}")
T = TypeVar("T")


class SessionBusy(Exception):
    """The session is busy or sandbox capacity is full; caller should show this plain message."""


class _WarmSandboxDead(Exception):
    """A warm-pool sandbox died or ended before being claimed; retry with a clean sandbox."""


def _refused_for_good(exc: Exception) -> bool:
    """Whether core looked at an event and will never take it, however often it is sent: it is malformed, or its task is gone.

    Anything else can come right by itself. A 400 or 404 may well be from a proxy, or from a core too old to know the route."""
    if not isinstance(exc, httpx.HTTPStatusError):
        return False
    if exc.response.status_code == 422:
        return True
    if exc.response.status_code != 404:
        return False
    try:
        said = exc.response.json()
    except ValueError:
        return False
    return isinstance(said, dict) and said.get("detail") == "unknown task"


@dataclass
class SavedHold:
    """Another session's saved files, kept from being cleaned up while we copy them. ``lost`` once that is no longer sure."""

    lost: bool = False


@dataclass
class SaveReport:
    """Outcome of an incremental workspace save pass."""

    state: str = "saved"  # 'none' | 'saved' | 'partial' | 'failed'
    changed: bool = False
    uploaded_blobs: int = 0
    saved_files: int = 0
    saved_bytes: int = 0
    unsaved: list[str] = field(default_factory=list)
    error: str = ""
    warning: str = ""
    elapsed_ms: float = 0.0
    save_seq: int = 0
    manifest_paths: tuple[str, ...] | None = None

    def as_payload(self) -> dict:
        if self.state not in ("partial", "failed"):
            return {}
        out: dict = {"save_state": self.state, "unsaved_files": list(self.unsaved)}
        if self.warning:
            out["save_warning"] = self.warning
        return out


@dataclass
class SessionLease:
    """An active, lease-protected hold on a running session and its sandbox."""

    session: dict
    sandbox: dict
    scope: dict
    lease: dict
    notice: str = ""
    worker: dict | None = None
    health_cached: bool = False
    recovering: bool = False
    synced_labels: frozenset[int] | None = None

    @property
    def session_id(self) -> str:
        return self.session["session_id"]

    @property
    def sandbox_id(self) -> str:
        return self.sandbox["sandbox_id"]

    @property
    def handle(self) -> dict:
        return self.sandbox["handle"]


class SessionManager:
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
        # Optional test hook invoked right after blob/manifest upload and right before Postgres commit_save.
        self._before_commit_hook: Callable[[str, int, str], Awaitable[None]] | None = None
        self._health_retry_delay: float = 0.2
        self._healthy_at: dict[str, float] = {}
        self._task_scope_key: dict[str, str] = {}
        self._refill_task: asyncio.Task | None = None

    def _note_healthy(self, sandbox_id: str | None) -> None:
        if not sandbox_id:
            return
        now = time.monotonic()
        if len(self._healthy_at) >= 2048:
            cutoff = now - max(60.0, float(self.limits.health_cache_seconds) * 2.0)
            self._healthy_at = {k: v for k, v in self._healthy_at.items() if v >= cutoff}
        self._healthy_at[sandbox_id] = now

    def _clear_healthy(self, sandbox_id: str | None) -> None:
        if sandbox_id:
            self._healthy_at.pop(sandbox_id, None)

    def _recently_healthy(self, sandbox_id: str | None) -> bool:
        ttl = float(self.limits.health_cache_seconds)
        if not sandbox_id or ttl <= 0:
            return False
        ts = self._healthy_at.get(sandbox_id)
        return ts is not None and (time.monotonic() - ts) < ttl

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

    # What core and our own log are told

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
        except Exception as exc:  # noqa: BLE001
            log.error("%s of session %s was not logged: %s", event, sess["session_id"], exc)
        await self._report_now(record, event_id)

    async def _note_use(self, call: Call, held: SessionLease) -> None:
        """Remember who works in the session now. A follow-up question's own record says so too, since it opened nothing."""
        sess, task_id, root_task_id = held.session, call.claims.task_id, call.claims.root_task
        if sess.get("last_task_id") == task_id:
            return
        try:
            used = await self.store.note_use(sess["session_id"], held.sandbox_id, task_id, root_task_id)
        except Exception as exc:  # noqa: BLE001
            log.error("the use of session %s was not logged: %s", sess["session_id"], exc)
            return
        sess.update(last_task_id=task_id, last_root_task_id=root_task_id)
        if used:
            await self._report_now(used, int(used.pop("event_id")))

    async def _report(self, record: dict, event_id: int | None) -> None:
        """Tell core about one event, and note that it needn't be told again. Raises if it has to be told later.

        Core keeps an event once however often it is sent, so sending one whose answer got lost does no harm."""
        refusal = None
        try:
            async with asyncio.timeout(AUDIT_SECONDS):
                await self.core.record_sandbox_audit(**record, source_event_id=event_id)
        except Exception as exc:
            if not _refused_for_good(exc):
                raise
            refusal = str(exc)[:500]
            log.error("core will not take %s of session %s: %s", record["event_kind"], record["session_id"], exc)
        if event_id is not None:
            await self.store.reported(event_id, refusal)

    async def _report_now(self, record: dict, event_id: int | None) -> None:
        try:
            await self._report(record, event_id)
        except Exception as exc:  # noqa: BLE001
            what = "will be sent to core again" if event_id is not None else "did not reach core's audit trail"
            log.error("%s of session %s %s: %r", record["event_kind"], record["session_id"], what, exc)

    async def _report_waiting(self) -> int:
        """Tell core what it couldn't be told when it happened, in order. Returns how many events are settled.

        An event that core trips over is passed by until the next round, so that it never holds up the others. If core
        doesn't answer at all, a few tries are enough."""
        settled, silent, after, until = 0, 0, 0, time.monotonic() + AUDIT_ROUND_SECONDS
        while rows := await self.store.unreported(after):
            for row in rows:
                if time.monotonic() >= until:
                    return settled
                after = int(row.pop("event_id"))
                try:
                    await self._report(row, after)
                    settled, silent = settled + 1, 0
                except Exception as exc:
                    log.warning("%s of session %s will be sent again: %r", row["event_kind"], row["session_id"], exc)
                    if not (isinstance(exc, httpx.HTTPStatusError) and exc.response.status_code == 500):
                        silent += 1
                    if silent >= 3:
                        raise
        return settled

    # Scope & session resolution

    async def _resolve_scope(self, call: Call, template: str = "python") -> tuple[dict, dict]:
        """Ask core which session this task belongs to, enforce reset markers and live label entitlements.

        Fails closed: if the requester lost access to any label in the session or the epoch was revoked, the session
        is closed permanently before refusing.
        """
        task_id = call.claims.task_id
        # Best-effort local hint so repeat calls on a labeled session validate labels in ONE sandbox_scope RPC.
        hint_key: str | None = self._task_scope_key.get(task_id)
        hint_sess: dict | None = None
        if hint_key:
            hint_sess = await self.store.find(hint_key)
        elif task_id != call.claims.root_task:
            hint_key = f"sub:{task_id}"
            hint_sess = await self.store.find(hint_key)
        elif hasattr(self.store, "find_by_last_task"):
            hint_sess = await self.store.find_by_last_task(task_id)
            if hint_sess:
                hint_key = str(hint_sess["scope_key"])
        hint_labels = list(hint_sess["label_ids"]) if (hint_sess and hint_sess.get("label_ids")) else []

        scope = await self.core.sandbox_scope(task_id, hint_labels)
        checked_labels: set[int] = set(hint_labels)

        if hint_sess is not None and scope["key"] == hint_key:
            existing: dict | None = hint_sess
        else:
            existing = await self.store.find(scope["key"])
            if hint_labels and not scope.get("allowed"):
                # Hint belonged to a different session; re-check without stale hint labels.
                scope = await self.core.sandbox_scope(task_id, [])
                checked_labels = set()

        if scope.get("revoked"):
            if existing:
                await self.close_session(existing["session_id"], "revoked")
            raise PermissionError("access changed; this session is closed")
        if not scope.get("running"):
            # A subagent's files are kept for its lead; upkeep closes the session once the whole run is over.
            if existing and existing["session_kind"] == "run":
                await self.close_session(existing["session_id"], "ended")
            raise PermissionError("task is no longer running")

        if existing and int(scope.get("reset_marker") or 0) > int(existing.get("reset_marker") or 0):
            await self.close_session(existing["session_id"], "reset")
            existing = None
            if checked_labels:
                # Re-check empty fresh session so pre-reset labels never block a fresh start.
                scope = await self.core.sandbox_scope(task_id, [])
                checked_labels = set()

        if not scope.get("allowed"):
            if existing:
                await self.close_session(existing["session_id"], "access_changed")
            raise PermissionError("access changed; this session is closed")

        if existing and existing.get("label_ids") and not set(existing["label_ids"]).issubset(checked_labels):
            recheck = await self.core.sandbox_scope(task_id, list(existing["label_ids"]))
            if not recheck.get("allowed"):
                await self.close_session(existing["session_id"], "revoked" if recheck.get("revoked") else "access_changed")
                raise PermissionError("access changed; this session is closed")
            if int(recheck.get("reset_marker") or 0) > int(existing.get("reset_marker") or 0):
                await self.close_session(existing["session_id"], "reset")
                existing = None
            scope = recheck

        sess = existing or await self.store.open_session(scope, template)
        if sess.pop("opened", False):
            await self._lifecycle(sess, "session.opened", call=call, detail={"template": template})
        # Re-check after open_session in case a concurrent caller opened it or adopted a legacy labeled sandbox.
        if sess.get("label_ids") and existing is None:
            recheck = await self.core.sandbox_scope(task_id, list(sess["label_ids"]))
            if not recheck.get("allowed"):
                await self.close_session(sess["session_id"], "revoked" if recheck.get("revoked") else "access_changed")
                raise PermissionError("access changed; this session is closed")
            scope = recheck
        self._remember_task_scope(task_id, str(scope["key"]))
        return scope, sess

    @asynccontextmanager
    async def use(
        self,
        call: Call,
        tool: str,
        *,
        kind: str = "use",
        template: str = "python",
        allow_cached_health: bool | None = None,
    ) -> AsyncIterator[SessionLease]:
        """Validate access, ensure a running sandbox for this session, hold a renewing lease for the call."""
        use_cached_health = (kind == "run") if allow_cached_health is None else bool(allow_cached_health)
        async with self.store.one_connection():
            scope, sess = await self._resolve_scope(call, template=template)
            sess, sb, lease, worker, health_cached = await self._acquire_lease(
                call, scope, sess, kind, tool, template, allow_cached_health=use_cached_health
            )
            notice = await self._take_notice(sess, call.claims.root_task)
            held = SessionLease(
                session=sess,
                sandbox=sb,
                scope=scope,
                lease=lease,
                notice=notice,
                worker=worker,
                health_cached=health_cached,
            )
            renewer = asyncio.create_task(self._renew_loop(held))
            try:
                await self._note_use(call, held)
                yield held
            except Exception:
                self._clear_healthy(held.sandbox_id)
                raise
            finally:
                renewer.cancel()
                with contextlib.suppress(asyncio.CancelledError):
                    await renewer
                with contextlib.suppress(Exception):
                    await self.store.give_back(held.lease)

    async def _renew_loop(self, held: SessionLease) -> None:
        lease_tick = max(1.0, self.limits.lease_seconds / 3.0)
        hb_tick = min(20.0, max(0.2, float(self.limits.supervisor_quiet_seconds) / 4.0))
        interval = min(lease_tick, hb_tick)
        last_renew = time.monotonic()
        w: dict | None = held.worker
        w_sbid: str = held.sandbox_id
        worker_dead_sbid: str | None = None
        while True:
            await asyncio.sleep(min(interval, 0.25) if held.recovering else interval)
            if held.recovering:
                continue
            lease_id = str(held.lease["lease_id"])
            sandbox_id = held.sandbox_id
            handle = held.handle
            if sandbox_id != w_sbid:
                w = held.worker
                w_sbid = sandbox_id
                worker_dead_sbid = None
                last_renew = 0.0
            now = time.monotonic()
            if now - last_renew >= lease_tick * 0.9 or lease_tick <= hb_tick:
                try:
                    ok = await self.store.renew(lease_id, self.limits.lease_seconds)
                    if not ok:
                        # If cached-health recovery swapped (or is swapping) to a replacement lease, keep renewing it!
                        if held.recovering or str(held.lease["lease_id"]) != lease_id:
                            w = held.worker
                            w_sbid = held.sandbox_id
                            worker_dead_sbid = None
                            last_renew = 0.0
                            continue
                        return
                    last_renew = now
                except Exception as exc:  # noqa: BLE001
                    # One lost answer must not cost a long step its session: ask again on the next round.
                    log.warning("lease %s was not renewed, trying again: %s", lease_id, exc)
            if held.recovering or held.sandbox_id != sandbox_id:
                w = held.worker
                w_sbid = held.sandbox_id
                worker_dead_sbid = None
                continue
            if worker_dead_sbid == sandbox_id:
                continue
            try:
                if w is None:
                    w = held.worker or await self.store.worker(sandbox_id)
                    if held.sandbox_id == sandbox_id:
                        held.worker = w
                        w_sbid = sandbox_id
                if w:
                    await self.worker.ping(handle, str(w["control_key"]), int(w["generation"]), wait=5)
                    self._note_healthy(sandbox_id)
            except WorkerEnded:
                self._clear_healthy(sandbox_id)
                w = None
                # Stop pinging this dead sandbox, but keep renewing held.lease until recovery swaps sandboxes
                # or the session ends / store.renew returns False.
                worker_dead_sbid = sandbox_id
                if held.recovering or held.sandbox_id != sandbox_id:
                    w = held.worker
                    w_sbid = held.sandbox_id
                    worker_dead_sbid = None
                continue
            except WorkerGone:
                # Worker may have restarted with a new generation/key; re-read on next tick.
                w = None
                if held.sandbox_id == sandbox_id:
                    held.worker = None
            except Exception as exc:  # noqa: BLE001
                log.debug("lease heartbeat ping for %s failed transiently: %s", sandbox_id, exc)

    async def _probe_bool(self, fn: Callable[[], Awaitable[bool]], *, retries: int = 2) -> bool | None:
        """Ask a yes/no backend health question, retrying transient errors; return None when still unknown."""
        attempts = max(1, retries + 1)
        for attempt in range(attempts):
            try:
                return bool(await fn())
            except Exception as exc:  # noqa: BLE001
                log.debug("sandbox health probe attempt %d/%d failed: %s", attempt + 1, attempts, exc)
                if attempt + 1 < attempts:
                    await asyncio.sleep(self._health_retry_delay * (2**attempt))
        return None

    async def _probe_alive_and_mark(self, handle: dict, expected_mark: str, *, retries: int = 2) -> tuple[str, str]:
        """Tri-state liveness + workspace mark probe: ('healthy' | 'dead' | 'unknown', reason)."""
        alive = await self._probe_bool(lambda: self.backend.alive(handle), retries=retries)
        if alive is False:
            return "dead", "dead"
        if alive is None:
            return "unknown", "alive_err"
        mark_ok = await self._probe_bool(lambda: self.backend.check_workspace_mark(handle, expected_mark), retries=retries)
        if mark_ok is False:
            return "dead", "lost"
        if mark_ok is None:
            return "unknown", "mark_err"
        return "healthy", "ok"

    async def _handle_unknown_health(self, sandbox_id: str | None) -> bool:
        """Record indeterminate health; return True only once the sandbox stayed unreachable past grace."""
        if not sandbox_id:
            return True
        self._clear_healthy(sandbox_id)
        return await self.store.mark_unreachable(sandbox_id, self.limits.health_unknown_seconds)

    async def _sandbox_healthy(self, sb: dict, *, worker: dict | None = None) -> tuple[str, str]:
        """Tri-state sandbox health check: ``('healthy' | 'dead' | 'unknown', reason)``.

        Only a definite negative answer (missing/exited pod or container, supervisor ``ended``, or wrong
        workspace marker) returns ``'dead'``. Transient API/network errors and timeouts return ``'unknown'``
        so callers keep the session alive and retry rather than destroying live Python variables.
        """
        handle = sb.get("handle") or {}
        if not handle:
            return "dead", "no_handle"
        sbid = sb.get("sandbox_id")
        need_clear_unreachable = bool(sbid) and ("unreachable_since" not in sb or sb.get("unreachable_since") is not None)
        is_alive = await self._probe_bool(lambda: self.backend.alive(handle))
        if is_alive is False:
            self._clear_healthy(sbid)
            return "dead", "dead"
        if is_alive is None:
            self._clear_healthy(sbid)
            return "unknown", "alive_err"
        w = worker if worker is not None else (await self.store.worker(sbid) if sbid else None)
        expected_mark = str((w or {}).get("workspace_mark") or sb.get("workspace_mark") or "")
        if w:
            pong: dict | None = None
            ping_state = "ok"
            for attempt in range(2):
                try:
                    pong = await self.worker.ping(handle, str(w["control_key"]), int(w["generation"]), wait=5)
                    ping_state = "ok"
                    break
                except WorkerEnded:
                    self._clear_healthy(sbid)
                    return "dead", "ended"
                except WorkerGone:
                    ping_state = "worker_gone"
                    break
                except (WorkerUnreachable, Exception) as exc:  # noqa: BLE001
                    log.debug("sandbox ping attempt %d/2 failed transiently for %s: %s", attempt + 1, sbid, exc)
                    ping_state = "ping_err"
                    if attempt == 0:
                        await asyncio.sleep(self._health_retry_delay)
            if ping_state == "ok" and pong is not None:
                if expected_mark and not pong.get("mark_ok", True):
                    self._clear_healthy(sbid)
                    return "dead", "workspace_lost"
                if need_clear_unreachable:
                    await self.store.clear_unreachable(sbid)
                self._note_healthy(sbid)
                return "healthy", "ok"
            # Supervisor died externally or ping timed out: verify workspace mark before deciding.
            mark_ok = await self._probe_bool(lambda: self.backend.check_workspace_mark(handle, expected_mark))
            if mark_ok is True:
                if need_clear_unreachable:
                    await self.store.clear_unreachable(sbid)
                self._note_healthy(sbid)
                return "healthy", ping_state
            if mark_ok is False:
                self._clear_healthy(sbid)
                return "dead", "lost"
            self._clear_healthy(sbid)
            return "unknown", f"{ping_state}_and_mark_err"
        mark_ok = await self._probe_bool(lambda: self.backend.check_workspace_mark(handle, expected_mark))
        if mark_ok is True:
            if need_clear_unreachable:
                await self.store.clear_unreachable(sbid)
            self._note_healthy(sbid)
            return "healthy", "ok"
        if mark_ok is False:
            self._clear_healthy(sbid)
            return "dead", "lost"
        self._clear_healthy(sbid)
        return "unknown", "mark_err"

    @staticmethod
    def _lost_sandbox_notice(sess: dict) -> str:
        has_files = bool(
            sess.get("snapshot_uri") and sess.get("snapshot_sha") and int(sess.get("snapshot_files") or 0) > 0
        )
        if has_files:
            return (
                "The sandbox was lost and replaced; your saved files were restored, "
                "but Python restarted so variables were lost."
            )
        return "The sandbox was lost and replaced; Python restarted so variables were lost."

    async def _acquire_lease(
        self,
        call: Call,
        scope: dict,
        sess: dict,
        kind: str,
        tool: str,
        template: str,
        *,
        allow_cached_health: bool = False,
    ) -> tuple[dict, dict, dict, dict | None, bool]:
        queue_deadline = time.monotonic() + self.limits.queue_wait
        busy_deadline: float | None = None
        last_wait: dict = {}
        next_reclaim = 0.0
        wait_delay = 0.025

        while True:
            status, lease, fresh, sb, worker = await self.store.take_with_context(
                sess["session_id"], kind, call.claims.task_id, tool, self.limits.lease_seconds
            )
            if status == "ok" and lease is not None:
                health = "dead"
                if fresh and sb and sb.get("handle"):
                    sbid = sb.get("sandbox_id")
                    if self._recently_healthy(sbid) and not sb.get("unreachable_since"):
                        if self.backend.name == "local":
                            # Fast in-process local check (~50us, zero subprocesses) skipping worker.ping().
                            expected_mark = str((worker or {}).get("workspace_mark") or "")
                            mark_ok = await self._probe_bool(
                                lambda h=sb["handle"], m=expected_mark: self.backend.check_workspace_mark(h, m)
                            )
                            if mark_ok is True:
                                return fresh, sb, lease, worker, False
                            health = "unknown" if mark_ok is None else "dead"
                            self._clear_healthy(sbid)
                        elif allow_cached_health:
                            # Remote backend verified healthy recently: skip pre-call alive() + ping() exec ONLY
                            # for callers with proven pre-handoff recovery (run_python via kind="run").
                            return fresh, sb, lease, worker, True
                        else:
                            health, _ = await self._sandbox_healthy(sb, worker=worker)
                            if health == "healthy":
                                return fresh, sb, lease, worker, False
                    else:
                        health, _ = await self._sandbox_healthy(sb, worker=worker)
                        if health == "healthy":
                            return fresh, sb, lease, worker, False
                await self.store.give_back(lease)
                if (
                    health == "unknown"
                    and sb
                    and sb.get("sandbox_id")
                    and not await self._handle_unknown_health(sb["sandbox_id"])
                ):
                    raise SessionBusy(
                        "This Python session is temporarily unreachable; please try again in a moment."
                    )
                if fresh:
                    self._clear_healthy(fresh.get("sandbox_id"))
                    await self.store.lose_sandbox(
                        fresh["session_id"],
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=fresh.get("sandbox_id"),
                    )
                    if sb and sb.get("sandbox_id"):
                        with contextlib.suppress(Exception):
                            await self._destroy_box(
                                sb["sandbox_id"], sb.get("handle") or self.backend.handle_for(sb["sandbox_id"])
                            )
                    sess = await self.store.session(fresh["session_id"]) or fresh
                wait_delay = 0.025
                continue

            if status == "busy":
                if busy_deadline is None:
                    busy_deadline = time.monotonic() + self.limits.busy_wait
                if time.monotonic() >= busy_deadline:
                    secs = int((lease or {}).get("seconds") or 0)
                    running_tool = (lease or {}).get("tool") or "a step"
                    raise SessionBusy(
                        f"This Python session is busy running {running_tool} ({secs}s so far). "
                        "Wait for it to finish and try again."
                    )
                await asyncio.sleep(wait_delay)
                wait_delay = min(0.25, wait_delay * 1.5)
                continue

            # Session is not currently running: inspect its state and start or wait for it.
            fresh = await self.store.session(sess["session_id"])
            if not fresh or fresh["state"] in ("closing", "closed", "failed"):
                # Re-resolve in case a reset just closed it; fails closed if access was revoked.
                scope, sess = await self._resolve_scope(call, template=template)
                wait_delay = 0.025
                continue
            sess = fresh

            if sess["state"] in ("starting", "saving"):
                if time.monotonic() >= queue_deadline:
                    raise SessionBusy("This Python session is still starting up. Please try again in a moment.")
                await asyncio.sleep(wait_delay)
                wait_delay = min(0.25, wait_delay * 1.5)
                continue

            if sess["state"] in ("waiting", "stopped"):
                act, info = await self.store.begin_start(
                    sess["session_id"], self.holder, self.backend.name, self.limits, self.limits.queue_wait
                )
                if act == "moved":
                    await asyncio.sleep(wait_delay)
                    wait_delay = min(0.25, wait_delay * 1.5)
                    continue
                if act == "wait":
                    last_wait = info
                    full = str(info.get("for") or "all")
                    if full in ("sub", "all") and time.monotonic() >= next_reclaim:
                        next_reclaim = time.monotonic() + 1.0
                        if await self._put_away_ended_subs(scope["requested_by"], sess["root_task_id"]):
                            wait_delay = 0.025
                            continue
                    sub = sess["session_kind"] == "sub"
                    # When the run's own subagents fill its limit, pausing another run's frees no place.
                    victim = None if info.get("own_run") else await self.store.pick_idle(
                        scope["requested_by"],
                        full,
                        self.holder,
                        self.limits,
                        exclude_root_task_id=sess["root_task_id"] if sub else None,
                        exclude_scope_key=scope.get("parent_scope_key") if sub else None,
                    )
                    if victim:
                        await self._finish_stop(victim)
                        wait_delay = 0.025
                        continue
                    if time.monotonic() >= queue_deadline:
                        raise SessionBusy(self._queue_message(last_wait))
                    await asyncio.sleep(wait_delay)
                    wait_delay = min(0.25, wait_delay * 1.5)
                    continue
                # act == "start": we hold the switch_by lock and own `info` (the sandbox row).
                wait_delay = 0.025
                try:
                    await self._bring_up(sess, info, call=call)
                except _WarmSandboxDead:
                    sess = await self.store.session(sess["session_id"]) or sess
                continue

            await asyncio.sleep(wait_delay)
            wait_delay = min(0.25, wait_delay * 1.5)

    async def _put_away(self, sess: dict) -> bool:
        """Take the sandbox of a subagent that is done and keep its files, which its lead may still ask for. What can't be
        saved goes with the sandbox: nobody is left to do anything about it."""
        row = await self.store.begin_stop(sess["session_id"], self.holder, self.limits.switch_seconds)
        return bool(row) and await self._finish_stop(row, force_age=True)

    async def _put_away_ended_subs(self, person: str, root_task_id: str) -> int:
        """Free the places of subagents that are done, now that they are needed, not at the next clean-up."""
        rows = await self.store.open_subs(person, root_task_id)
        if not rows:
            return 0
        try:
            checked = await self.core.check_sandbox_scopes([self._scope_ref(r) for r in rows])
        except Exception as exc:  # noqa: BLE001
            log.warning("could not ask which subagents are done: %s", exc)
            return 0
        freed = 0
        for row, status in zip(rows, checked, strict=False):
            if not status.get("alive"):
                await self.close_session(row["session_id"], "ended")
                freed += 1
            elif status.get("running") is False:
                freed += await self._put_away(row)
        return freed

    @staticmethod
    def _queue_message(wait: dict) -> str:
        reason = wait.get("for")
        place = wait.get("place") or 1
        if reason == "person":
            return (
                "You already have the maximum number of active Python sessions running. "
                "Wait a moment or start fresh on an idle chat, then try again."
            )
        if reason == "background":
            return f"Background Python sessions are currently at capacity (position #{place} in queue). Try again shortly."
        if reason == "sub":
            return (
                "As many subagents as may have a Python sandbox at once already do. "
                "Wait for one of them to finish, then try again."
            )
        return f"All Python sandboxes are currently in use (position #{place} in queue). Please try again shortly."

    async def _bring_up(self, sess: dict, box: dict, *, call: Call | None = None) -> None:
        """Create (if not from warm pool), write workspace marker, start Python worker, restore saved files, mark ready."""
        session_id = sess["session_id"]
        sandbox_id = box["sandbox_id"]
        handle: dict | None = box.get("handle") or None
        w: dict | None = None
        try:
            if box["status"] == "starting":
                handle = await self.backend.create(sandbox_id, box["template"])
                ws_mark = secrets.token_hex(16)
                await self.backend.write_workspace_mark(handle, ws_mark)
                ok = await self.store.created(sandbox_id, handle)
                if not ok:
                    await self._destroy_box(sandbox_id, handle, call=call)
                    return
                await self._lifecycle(
                    sess, "sandbox.created", call=call, sandbox_id=sandbox_id,
                    detail={"template": box["template"], "backend": box["backend"]},
                )  # fmt: skip
                w = await self._start_worker(sandbox_id, handle, gen=1, ws_mark=ws_mark)
                self._note_healthy(sandbox_id)
            else:
                # Claimed from warm pool: verify sandbox and supervisor are healthy (not self-ended or wiped).
                w = await self.store.worker(sandbox_id)
                health, why = await self._sandbox_healthy(box, worker=w)
                if health != "healthy":
                    raise _WarmSandboxDead(f"warm sandbox unavailable ({why})")
                assert handle is not None
                await self._lifecycle(
                    sess, "sandbox.claimed", call=call, sandbox_id=sandbox_id,
                    detail={"template": box["template"], "backend": box["backend"]},
                )  # fmt: skip
                ws_mark = str((w or {}).get("workspace_mark") or "")
                if not ws_mark:
                    ws_mark = secrets.token_hex(16)
                    await self.backend.write_workspace_mark(handle, ws_mark)
                    if w:
                        await self.store.set_workspace_mark(sandbox_id, ws_mark)
                if not w:
                    w = await self._start_worker(sandbox_id, handle, gen=1, ws_mark=ws_mark)
                self._note_healthy(sandbox_id)
                # Refill the warm pool asynchronously right away instead of waiting up to upkeep_seconds.
                self._trigger_warm_refill()

            if sess.get("snapshot_uri") and sess.get("snapshot_sha"):
                on_progress = self._make_switch_progress(session_id)

                # Keep the supervisor heartbeated during large/slow restores, independent of upkeep_loop.
                async def _ping_restore() -> None:
                    tick = min(20.0, max(0.2, float(self.limits.supervisor_quiet_seconds) / 4.0))
                    while True:
                        await asyncio.sleep(tick)
                        if w and handle:
                            with contextlib.suppress(Exception):
                                await self.worker.ping(handle, str(w["control_key"]), int(w["generation"]), wait=5)

                pinger = asyncio.create_task(_ping_restore())
                try:
                    if str(sess["snapshot_uri"]).endswith(".json"):
                        restored, missing = await self._restore_manifest(sess, handle, on_progress=on_progress)
                        if missing:
                            if not restored:
                                await self.store.clear_broken_snapshot(session_id)
                                await self.store.set_notice(
                                    session_id,
                                    "Saved files from the previous sandbox were no longer available; started with a clean workspace.",
                                )
                            else:
                                shown = ", ".join(missing[:8]) + (f" (+{len(missing) - 8} more)" if len(missing) > 8 else "")
                                await self.store.set_notice(
                                    session_id,
                                    f"Restored {len(restored)} saved file(s), but {len(missing)} file(s) were missing from storage "
                                    f"and could not be restored: {shown}. Python restarted so variables were lost.",
                                )
                    else:
                        archive = await self.snapshots.load(sess["snapshot_uri"], sess["snapshot_sha"])
                        await self.backend.unpack(handle, archive, on_progress=on_progress)
                except SnapshotMissing:
                    await self.store.clear_broken_snapshot(session_id)
                    await self.store.set_notice(
                        session_id,
                        "Saved files from the previous sandbox were no longer available; started with a clean workspace.",
                    )
                finally:
                    pinger.cancel()
                    with contextlib.suppress(asyncio.CancelledError):
                        await pinger

            if not await self.store.started(session_id, self.holder):
                await self._destroy_box(sandbox_id, handle, call=call)
        except Exception:
            await self.store.lose_sandbox(session_id, "", sandbox_id=sandbox_id)
            with contextlib.suppress(Exception):
                await self._destroy_box(sandbox_id, handle or self.backend.handle_for(sandbox_id), call=call)
            raise

    def _make_switch_progress(self, session_id: str) -> Callable[[], Awaitable[None]]:
        """Return a throttled callback that extends ``switch_until`` while transfer bytes keep moving."""
        min_gap = min(5.0, max(0.1, float(self.limits.switch_seconds) / 4.0))
        last_extended = 0.0

        async def _bump() -> None:
            nonlocal last_extended
            now = time.monotonic()
            if now - last_extended < min_gap:
                return
            last_extended = now
            with contextlib.suppress(Exception):
                await self.store.extend_switch(session_id, self.holder, self.limits.switch_seconds)

        return _bump

    async def _restore_manifest(
        self,
        sess: dict,
        handle: dict,
        *,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> tuple[list[str], list[str]]:
        """Load and verify the committed manifest JSON and restore every verified blob into ``/work``.

        Small files (``<= SMALL_FILE_BYTES``) are restored in size-limited tar batches; large files stream
        individually. Returns ``(restored_paths, missing_paths)``. Raises ``SnapshotMissing`` if the manifest
        itself is missing, corrupted, or fails scope verification.
        """
        raw = await self.snapshots.load(sess["snapshot_uri"], sess["snapshot_sha"])
        try:
            doc = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, ValueError) as exc:
            raise SnapshotMissing("corrupt manifest json") from exc
        if (
            not isinstance(doc, dict)
            or doc.get("version") != 1
            or doc.get("session_id") != sess["session_id"]
            or doc.get("space_id") != sess["space_id"]
            or int(doc.get("epoch", -1)) != int(sess["epoch"])
        ):
            raise SnapshotMissing("manifest scope mismatch")
        files = doc.get("files")
        if not isinstance(files, dict):
            raise SnapshotMissing("manifest files invalid")
        specs: list[dict] = []
        missing: list[str] = []
        for rel_path, meta in sorted(files.items()):
            if not isinstance(meta, dict) or not meta.get("sha256"):
                missing.append(str(rel_path))
                continue
            specs.append(self._file_spec(str(rel_path), meta, self._blob_uri(sess, meta)))
        restored, gone = await self._place_files(handle, specs, on_progress=on_progress)
        return restored, missing + gone

    def _blob_uri(self, sess: dict, meta: dict) -> str:
        """Where a session keeps the content of one of its manifest entries."""
        return self.snapshots.blob_place(
            sess["space_id"], int(sess["epoch"]), sess["session_id"], str(meta["sha256"]), nonce=str(meta.get("nonce") or "") or None
        )

    @staticmethod
    def _file_spec(path: str, meta: dict, uri: str) -> dict:
        """One manifest entry, and where its bytes are, as the backend wants it for placing the file."""
        return {
            "path": path,
            "uri": uri,
            "sha256": str(meta["sha256"]),
            "bytes": int(meta["bytes"]) if meta.get("bytes") is not None else -1,
            "mtime_ns": int(meta.get("mtime_ns") or 0),
            "mode": int(meta.get("mode") or 0o644),
        }

    async def _place_files(
        self, handle: dict, specs: list[dict], *, on_progress: Callable[[], Awaitable[None]] | None = None
    ) -> tuple[list[str], list[str]]:
        """Write stored files into ``/work``, small ones together. Returns ``(placed_paths, missing_paths)``."""
        small_items = [s for s in specs if 0 <= s["bytes"] <= SMALL_FILE_BYTES]
        large_items = [s for s in specs if not 0 <= s["bytes"] <= SMALL_FILE_BYTES]
        restored: list[str] = []
        missing: list[str] = []
        if small_items:
            batch_ok, batch_missing = await self.backend.restore_work_files_batch(
                handle, small_items, snapshots=self.snapshots, on_progress=on_progress
            )
            restored.extend(batch_ok)
            missing.extend(batch_missing)

        for spec in large_items:
            try:
                await self.backend.restore_work_file(
                    handle,
                    spec["path"],
                    uri=spec["uri"],
                    sha256=spec["sha256"],
                    mtime_ns=spec["mtime_ns"],
                    mode=spec["mode"],
                    snapshots=self.snapshots,
                    on_progress=on_progress,
                )
                restored.append(spec["path"])
            except SnapshotMissing:
                missing.append(spec["path"])
        return restored, missing

    async def _start_worker(self, sandbox_id: str, handle: dict, gen: int, *, ws_mark: str = "") -> dict:
        key = secrets.token_hex(32)
        await self.store.set_worker(sandbox_id, gen, key, workspace_mark=ws_mark)
        await self.worker.start(
            handle, key, gen, max_quiet=self.limits.supervisor_quiet_seconds, ws_mark=ws_mark
        )
        return {"sandbox_id": sandbox_id, "generation": gen, "control_key": key, "workspace_mark": ws_mark}

    async def _restart_worker(self, session_id: str, sandbox_id: str, handle: dict, *, ws_mark: str = "") -> dict:
        prev = await self.store.worker(sandbox_id)
        gen = (int(prev["generation"]) if prev else 0) + 1
        await self.backend.stop_processes(handle)
        if not ws_mark:
            ws_mark = str((prev or {}).get("workspace_mark") or "")
        w = await self._start_worker(sandbox_id, handle, gen, ws_mark=ws_mark)
        await self.store.forget_python(session_id)
        return w

    async def _take_notice(self, sess: dict, root_task_id: str) -> str:
        text = str(sess.get("notice") or "")
        seq = int(sess.get("notice_seq") or 0)
        if not text or seq <= 0:
            return ""
        _, _, seen = await self.store.unrecorded(sess["session_id"], root_task_id)
        if seq > seen:
            await self.store.notice_seen(sess["session_id"], root_task_id, seq)
            return text
        return ""

    # Immediate & periodic incremental saving

    async def _retry(self, fn: Callable[[], Awaitable[T]]) -> T:
        attempts = max(1, int(self.limits.save_retries))
        last_exc: Exception | None = None
        for attempt in range(attempts):
            try:
                return await fn()
            except Exception as exc:  # noqa: BLE001
                last_exc = exc
                if attempt + 1 < attempts:
                    await asyncio.sleep(0.1 * (2**attempt))
        assert last_exc is not None
        raise last_exc

    @staticmethod
    def _format_save_warning(state: str, unsaved: list[str], error: str, reasons: dict[str, str] | None = None) -> str:
        if state == "partial":
            shown = ", ".join(
                f"{p} ({reasons[p]})" if reasons and p in reasons else p for p in unsaved[:8]
            )
            extra = f" (+{len(unsaved) - 8} more)" if len(unsaved) > 8 else ""
            return (
                f"Warning: {len(unsaved)} file(s) could not be saved to durable storage: {shown}{extra}. "
                "They remain in the live sandbox while limits allow, but will be lost if the sandbox stops or is evicted."
            )
        if state == "failed":
            names = ", ".join(unsaved[:8]) + (f" (+{len(unsaved) - 8} more)" if len(unsaved) > 8 else "")
            which = f" Unsaved files: {names}." if names else ""
            return (
                f"Warning: failed to save workspace files to durable storage ({error or 'storage error'}).{which} "
                "The sandbox will stay alive as long as limits allow."
            )
        return ""

    async def save_workspace(
        self,
        held_or_sess: SessionLease | dict,
        *,
        handle: dict | None = None,
        interim: bool = False,
        own_paths: set[str] | None = None,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> SaveReport:
        """Save the changed files, and say what happened. A save that breaks never takes the step's own result with it."""
        try:
            return await self._save_workspace(
                held_or_sess, handle=handle, interim=interim, own_paths=own_paths, on_progress=on_progress
            )
        except Exception as exc:
            in_use = isinstance(held_or_sess, SessionLease)
            session_id = held_or_sess.session_id if in_use else held_or_sess["session_id"]
            sandbox_id = held_or_sess.sandbox_id if in_use else str(held_or_sess.get("sandbox_id") or "")
            log.exception("saving the files of session %s failed", session_id)
            err = str(exc)[:200] or type(exc).__name__
            with contextlib.suppress(Exception):
                info = await self.store.save_info(session_id)
                await self.store.record_save_failure(session_id, sandbox_id, err, info.unsaved_files if info else [])
            return SaveReport(state="failed", error=err, warning=self._format_save_warning("failed", [], err))

    async def _save_workspace(
        self,
        held_or_sess: SessionLease | dict,
        *,
        handle: dict | None = None,
        interim: bool = False,
        own_paths: set[str] | None = None,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> SaveReport:
        """Incrementally save changed files in ``/work`` under the session's prefix and switch the manifest atomically.

        When ``interim=True`` (mid-step) or another tool/background job is active on the session, files open for
        writing or modified within ``save_settle_seconds`` (other than this call's ``own_paths``) are not saved as
        complete; their previous complete copy is preserved in the manifest.
        """
        t0 = time.perf_counter()
        if isinstance(held_or_sess, SessionLease):
            session_id = held_or_sess.session_id
            sandbox_id = held_or_sess.sandbox_id
            box_handle = handle or held_or_sess.handle
            held_lease: SessionLease | None = held_or_sess
            lease_id: str | None = held_or_sess.lease.get("lease_id")
        else:
            session_id = held_or_sess["session_id"]
            sandbox_id = str(held_or_sess.get("sandbox_id") or "")
            box_handle = handle or {}
            held_lease = None
            lease_id = None

        if not sandbox_id or not box_handle:
            return SaveReport(state="none", elapsed_ms=round((time.perf_counter() - t0) * 1000, 2))

        for _ in range(4):
            info = await self.store.save_info(
                session_id, exclude_lease_id=lease_id, check_other_leases=not interim
            )
            if not info or info.state not in HOLDS_SANDBOX or info.sandbox_id != sandbox_id:
                return SaveReport(
                    state="failed",
                    error="sandbox was lost or closed before files could be saved",
                    warning=(
                        "Warning: the sandbox was lost or closed before this step's changes could be saved; "
                        "previously saved files remain intact and will be restored on the next step."
                    ),
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=info.save_seq if info else 0,
                )
            space_id = info.space_id
            epoch = info.epoch
            expected_seq = info.save_seq
            prev_state = info.save_state
            known: dict[str, dict] = dict(info.snapshot_manifest)
            other_active = (not interim) and info.other_active_leases
            concurrent_writer = interim or other_active or info.has_jobs

            try:
                scan = await self.backend.scan_work(
                    box_handle,
                    known,
                    max_files=5000,
                    max_file_bytes=self.limits.snapshot_max_file_bytes,
                    interim=interim,
                    settle_seconds=self.limits.save_settle_seconds,
                    check_open_write=concurrent_writer,
                    own_paths=own_paths,
                    expected_mark=info.workspace_mark,
                )
            except Exception as exc:  # noqa: BLE001
                err = str(exc)[:300]
                probe_state, _ = await self._probe_alive_and_mark(box_handle, info.workspace_mark)
                if probe_state == "dead":
                    notice = self._lost_sandbox_notice(
                        {
                            "snapshot_uri": info.snapshot_uri,
                            "snapshot_sha": info.snapshot_sha,
                            "snapshot_files": info.snapshot_files,
                        }
                    )
                    await self.store.lose_sandbox(session_id, notice, sandbox_id=sandbox_id)
                    with contextlib.suppress(Exception):
                        await self._destroy_box(sandbox_id, box_handle)
                else:
                    if probe_state == "unknown":
                        await self._handle_unknown_health(sandbox_id)
                    await self.store.record_save_failure(session_id, sandbox_id, err, list(info.unsaved_files))
                return SaveReport(
                    state="failed",
                    error=err,
                    warning=self._format_save_warning("failed", [], err),
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            if scan.get("workspace_lost"):
                self._clear_healthy(sandbox_id)
                log.warning(
                    "workspace marker missing or supervisor ended for session %s sandbox %s; preserving saved manifest",
                    session_id,
                    sandbox_id,
                )
                notice = self._lost_sandbox_notice(
                    {
                        "snapshot_uri": info.snapshot_uri,
                        "snapshot_sha": info.snapshot_sha,
                        "snapshot_files": info.snapshot_files,
                    }
                )
                await self.store.lose_sandbox(session_id, notice, sandbox_id=sandbox_id)
                with contextlib.suppress(Exception):
                    await self._destroy_box(sandbox_id, box_handle)
                return SaveReport(
                    state="failed",
                    error="workspace was lost; saved files preserved for restore",
                    warning=(
                        "Warning: the sandbox workspace was lost; previously saved files were preserved "
                        "and will be restored on the next step."
                    ),
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            self._note_healthy(sandbox_id)
            no_changes = not scan["changed"] and not scan["deleted"] and not scan["over_limit"]
            if no_changes and (interim or prev_state in ("saved", "none")):
                return SaveReport(
                    state=prev_state,
                    changed=False,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                    manifest_paths=tuple(sorted(known.keys())),
                )

            unstable_set: set[str] = set(scan["unstable"])
            over_limit_reasons: dict[str, str] = {p: r for p, r in scan["over_limit"]}
            hashed_changed: list[dict] = []

            for entry in scan["changed"]:
                if entry.get("sha256"):
                    hashed_changed.append(entry)
                    continue
                hashed = await self.backend.hash_work_file(
                    box_handle,
                    entry["path"],
                    expected_size=int(entry["bytes"]),
                    expected_mtime_ns=int(entry["mtime_ns"]),
                    max_bytes=self.limits.snapshot_max_file_bytes,
                )
                if hashed is None and not concurrent_writer:
                    # File moved right at step end: wait briefly and re-stat once so we get a clean snapshot.
                    await asyncio.sleep(0.05)
                    rescan = await self.backend.scan_work(
                        box_handle,
                        known,
                        max_files=5000,
                        max_file_bytes=self.limits.snapshot_max_file_bytes,
                        interim=False,
                        settle_seconds=0.0,
                        check_open_write=False,
                        expected_mark=info.workspace_mark,
                    )
                    if rescan.get("workspace_lost"):
                        notice = self._lost_sandbox_notice(
                            {
                                "snapshot_uri": info.snapshot_uri,
                                "snapshot_sha": info.snapshot_sha,
                                "snapshot_files": info.snapshot_files,
                            }
                        )
                        await self.store.lose_sandbox(session_id, notice, sandbox_id=sandbox_id)
                        with contextlib.suppress(Exception):
                            await self._destroy_box(sandbox_id, box_handle)
                        return SaveReport(
                            state="failed",
                            error="workspace was lost; saved files preserved for restore",
                            warning=(
                                "Warning: the sandbox workspace was lost; previously saved files were preserved "
                                "and will be restored on the next step."
                            ),
                            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                            save_seq=expected_seq,
                        )
                    match = next((c for c in rescan["changed"] if c["path"] == entry["path"]), None)
                    if match:
                        hashed = await self.backend.hash_work_file(
                            box_handle,
                            match["path"],
                            expected_size=int(match["bytes"]),
                            expected_mtime_ns=int(match["mtime_ns"]),
                            max_bytes=self.limits.snapshot_max_file_bytes,
                        )
                if hashed is None:
                    unstable_set.add(entry["path"])
                else:
                    hashed_changed.append({"path": entry["path"], **hashed})

            new_files: dict[str, dict] = dict(scan["unchanged"])
            # Preserve the last complete version of any file that is currently still being written.
            for p in unstable_set:
                if p in known:
                    new_files[p] = known[p]

            total_bytes = sum(int(m["bytes"]) for m in new_files.values())
            to_include: dict[str, dict] = {}
            for entry in sorted(hashed_changed, key=lambda e: (int(e["bytes"]), str(e["path"]))):
                p = entry["path"]
                sz = int(entry["bytes"])
                if total_bytes + sz > self.limits.snapshot_max_bytes:
                    over_limit_reasons[p] = f"exceeds {self.limits.snapshot_max_bytes // 1_000_000} MB workspace save limit"
                    continue
                to_include[p] = entry
                total_bytes += sz

            if interim and not to_include and not scan["deleted"] and not over_limit_reasons:
                return SaveReport(
                    state=prev_state,
                    changed=False,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            shas_needed = sorted({e["sha256"] for e in to_include.values()})
            already = await self.store.existing_blobs(session_id, shas_needed)
            # Verify any deduplicated blobs for changed/rewritten files still exist in storage (concurrently).
            if already:
                head_sem = asyncio.Semaphore(_S3_CONCURRENCY)

                async def _check_exists(
                    sha_k: str, uri_k: str, sem: asyncio.Semaphore = head_sem
                ) -> tuple[str, str, bool]:
                    async with sem:
                        try:
                            return sha_k, uri_k, bool(await self.snapshots.exists(uri_k))
                        except Exception:  # noqa: BLE001
                            return sha_k, uri_k, False

                vanished_uris: list[str] = []
                for sha_k, uri_k, present in await asyncio.gather(
                    *(_check_exists(sha, existing_uri) for sha, existing_uri in list(already.items()))
                ):
                    if not present:
                        vanished_uris.append(uri_k)
                        already.pop(sha_k, None)
                if vanished_uris:
                    await self.store.invalidate_blobs(session_id, vanished_uris)

            # Deduplicate uploads by SHA-256 within this pass, giving each new upload a unique URI nonce.
            by_sha: dict[str, list[dict]] = {}
            for entry in to_include.values():
                if entry["sha256"] not in already:
                    by_sha.setdefault(entry["sha256"], []).append(entry)

            uploaded_blobs = 0
            storage_errors: dict[str, str] = {}
            small_specs: list[dict] = []
            large_specs: list[tuple[str, list[dict], dict, str]] = []
            sha_uris: dict[str, str] = {}
            blobs_to_register: list[tuple[str, str, int]] = []
            for sha, entries in by_sha.items():
                rep = entries[0]
                nonce = new_blob_nonce()
                blob_uri = self.snapshots.blob_place(space_id, epoch, session_id, sha, nonce=nonce)
                blobs_to_register.append((sha, blob_uri, int(rep["bytes"])))
                sha_uris[sha] = blob_uri
                if int(rep["bytes"]) <= SMALL_FILE_BYTES:
                    small_specs.append({**rep, "sha256": sha, "uri": blob_uri})
                else:
                    large_specs.append((sha, entries, rep, blob_uri))
            if blobs_to_register:
                await self.store.register_blobs(session_id, blobs_to_register)

            if small_specs:
                batch_outcomes = await self.backend.upload_work_files_batch(
                    box_handle,
                    small_specs,
                    max_bytes=self.limits.snapshot_max_file_bytes,
                    snapshots=self.snapshots,
                    space=space_id,
                    on_progress=on_progress,
                    retry=self._retry,
                )
                uploaded_small_uris: list[str] = []
                for spec in small_specs:
                    sha = spec["sha256"]
                    entries = by_sha[sha]
                    blob_uri = sha_uris[sha]
                    outcome, detail = batch_outcomes.get(sha, ("unstable", "missing from batch"))
                    if outcome == "ok":
                        uploaded_small_uris.append(blob_uri)
                        already[sha] = blob_uri
                        uploaded_blobs += 1
                    elif outcome == "unstable":
                        for e in entries:
                            unstable_set.add(e["path"])
                            if e["path"] in known:
                                new_files[e["path"]] = known[e["path"]]
                    else:
                        err_s = detail or "storage error"
                        for e in entries:
                            storage_errors[e["path"]] = err_s
                if uploaded_small_uris:
                    await self.store.mark_blobs_uploaded(session_id, uploaded_small_uris)

            for sha, entries, rep, blob_uri in large_specs:
                try:
                    ok = await self._retry(
                        lambda r=rep, u=blob_uri, s=sha, sp=space_id: self.backend.upload_work_file(
                            box_handle,
                            r["path"],
                            expected_sha=s,
                            expected_size=int(r["bytes"]),
                            expected_mtime_ns=int(r["mtime_ns"]),
                            max_bytes=self.limits.snapshot_max_file_bytes,
                            snapshots=self.snapshots,
                            uri=u,
                            space=sp,
                            on_progress=on_progress,
                        )
                    )
                except Exception as exc:  # noqa: BLE001
                    err_s = str(exc)[:200] or type(exc).__name__
                    for e in entries:
                        storage_errors[e["path"]] = err_s
                    continue
                if not ok:
                    for e in entries:
                        unstable_set.add(e["path"])
                        if e["path"] in known:
                            new_files[e["path"]] = known[e["path"]]
                    continue
                await self.store.mark_blob_uploaded(session_id, blob_uri)
                already[sha] = blob_uri
                uploaded_blobs += 1

            for p, entry in to_include.items():
                if p in storage_errors or p in unstable_set:
                    continue
                if entry["sha256"] in already:
                    item_meta: dict = {
                        "sha256": entry["sha256"],
                        "bytes": int(entry["bytes"]),
                        "mtime_ns": int(entry["mtime_ns"]),
                        "mode": int(entry["mode"]),
                    }
                    b_nonce = self.snapshots.blob_nonce_from_uri(already[entry["sha256"]])
                    if b_nonce:
                        item_meta["nonce"] = b_nonce
                    new_files[p] = item_meta

            # A file that didn't get through keeps its last saved copy. The others are saved all the same.
            for p in storage_errors:
                if p in known:
                    new_files[p] = known[p]
            if storage_errors and new_files == known:
                unsaved = sorted(set(storage_errors.keys()) | set(over_limit_reasons.keys()))
                err_msg = next(iter(storage_errors.values()))
                await self.store.record_save_failure(session_id, sandbox_id, err_msg, unsaved)
                warning = self._format_save_warning("failed", unsaved, err_msg)
                return SaveReport(
                    state="failed",
                    changed=True,
                    uploaded_blobs=uploaded_blobs,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    unsaved=unsaved,
                    error=err_msg,
                    warning=warning,
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            # On interim/concurrent passes, if every candidate turned out unstable and nothing else changed, skip writing a manifest.
            if (interim or other_active) and new_files == known and not over_limit_reasons:
                return SaveReport(
                    state=prev_state,
                    changed=False,
                    uploaded_blobs=uploaded_blobs,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            # Build, write, and atomically commit the immutable manifest.
            next_seq = expected_seq + 1
            report_unstable = set() if concurrent_writer else set(unstable_set)
            unsaved_final = sorted(set(over_limit_reasons.keys()) | report_unstable | set(storage_errors))
            reasons = {**over_limit_reasons, **storage_errors}
            for p in report_unstable:
                reasons.setdefault(p, "file kept changing while saving")
            save_state = "partial" if unsaved_final else "saved"
            save_error = "; ".join(f"{p}: {reasons.get(p, 'not saved')}" for p in unsaved_final[:5])

            manifest_uri = self.snapshots.manifest_place(space_id, epoch, session_id, next_seq)
            manifest_doc = {
                "version": 1,
                "session_id": session_id,
                "space_id": space_id,
                "epoch": epoch,
                "seq": next_seq,
                "saved_at": datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ"),
                "files": new_files,
                "unsaved": unsaved_final,
            }
            manifest_bytes = json.dumps(manifest_doc, sort_keys=True, separators=(",", ":")).encode("utf-8")
            manifest_sha = digest(manifest_bytes)
            await self.store.register_manifest(session_id, manifest_uri, next_seq)

            try:
                await self._retry(lambda u=manifest_uri, b=manifest_bytes, sp=space_id: self.snapshots.save(u, sp, b))
            except Exception as exc:  # noqa: BLE001
                err_msg = str(exc)[:200] or type(exc).__name__
                unsaved = sorted(set(to_include.keys()) | set(scan["deleted"]) | set(unsaved_final))
                await self.store.record_save_failure(session_id, sandbox_id, err_msg, unsaved)
                return SaveReport(
                    state="failed",
                    changed=True,
                    uploaded_blobs=uploaded_blobs,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    unsaved=unsaved,
                    error=err_msg,
                    warning=self._format_save_warning("failed", unsaved, err_msg),
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            if self._before_commit_hook is not None:
                await self._before_commit_hook(session_id, next_seq, manifest_uri)

            referenced_uris = sorted(
                {
                    self.snapshots.blob_place(
                        space_id, epoch, session_id, str(m["sha256"]), nonce=str(m.get("nonce") or "") or None
                    )
                    for m in new_files.values()
                    if m.get("sha256")
                }
            )
            total_manifest_bytes = sum(int(m["bytes"]) for m in new_files.values())
            commit_status, committed_seq = await self.store.commit_save(
                session_id,
                sandbox_id,
                expected_seq,
                manifest_uri=manifest_uri,
                manifest_sha=manifest_sha,
                manifest_files=new_files,
                total_bytes=total_manifest_bytes,
                unsaved_files=unsaved_final,
                save_state=save_state,
                save_error=save_error,
                referenced_uris=referenced_uris,
            )
            if commit_status == "conflict":
                continue
            if commit_status != "ok":
                return SaveReport(
                    state="failed",
                    error="session closed or moved during save",
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            if held_lease is not None:
                held_lease.session.update(
                    {
                        "save_seq": committed_seq,
                        "save_state": save_state,
                        "save_error": save_error,
                        "unsaved_files": unsaved_final,
                        "snapshot_uri": manifest_uri,
                        "snapshot_sha": manifest_sha,
                        "snapshot_bytes": total_manifest_bytes,
                        "snapshot_files": len(new_files),
                        "snapshot_manifest": new_files,
                    }
                )
            warning = self._format_save_warning(save_state, unsaved_final, save_error, reasons)
            return SaveReport(
                state=save_state,
                changed=True,
                uploaded_blobs=uploaded_blobs,
                saved_files=len(new_files),
                saved_bytes=total_manifest_bytes,
                unsaved=unsaved_final,
                error=save_error,
                warning=warning,
                elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                save_seq=committed_seq,
                manifest_paths=tuple(sorted(set(new_files.keys()) | set(unsaved_final))),
            )

        return SaveReport(
            state="failed",
            error="concurrent save conflict",
            warning=self._format_save_warning("failed", [], "concurrent save conflict"),
            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
        )

    async def run_with_periodic_save(
        self,
        held: SessionLease,
        coro: Awaitable[T],
        *,
        on_cancel: Callable[[], Awaitable[object]] | None = None,
    ) -> tuple[T, SaveReport]:
        """Run ``coro`` while periodically saving completed files, then ALWAYS run a final save pass before returning."""
        stop_periodic = asyncio.Event()

        async def _periodic() -> None:
            interval = max(0.1, float(self.limits.save_interval_seconds))
            while not stop_periodic.is_set():
                try:
                    await asyncio.wait_for(stop_periodic.wait(), timeout=interval)
                    return
                except TimeoutError:
                    pass
                if stop_periodic.is_set():
                    return
                try:
                    await self.save_workspace(held, interim=True)
                except asyncio.CancelledError:
                    raise
                except Exception as exc:  # noqa: BLE001
                    log.warning("periodic save for %s failed: %s", held.session_id, exc)

        periodic_task = asyncio.create_task(_periodic())
        cancelled = False
        try:
            result = await coro
        except asyncio.CancelledError:
            cancelled = True
            stop_periodic.set()
            periodic_task.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await periodic_task
            if on_cancel is not None:
                with contextlib.suppress(Exception):
                    await asyncio.shield(asyncio.wait_for(on_cancel(), timeout=5.0))
                await asyncio.sleep(0.1)
            with contextlib.suppress(Exception):
                if await self.backend.alive(held.handle):
                    await asyncio.shield(asyncio.wait_for(self.save_workspace(held, interim=False), timeout=15.0))
            raise
        except WorkerGone:
            # Supervisor/sandbox died abruptly mid-step (e.g. kill or eviction): never flush half-written files
            # that SIGKILL just forced closed; completed files are already captured by periodic saves.
            stop_periodic.set()
            periodic_task.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await periodic_task
            raise
        except Exception:
            stop_periodic.set()
            periodic_task.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await periodic_task
            with contextlib.suppress(Exception):
                if await self.backend.alive(held.handle):
                    await self.save_workspace(held, interim=False)
            raise
        finally:
            if not cancelled and not periodic_task.done():
                stop_periodic.set()
                try:
                    await asyncio.wait_for(periodic_task, timeout=15.0)
                except (TimeoutError, asyncio.CancelledError, Exception):  # noqa: BLE001
                    periodic_task.cancel()
                    with contextlib.suppress(asyncio.CancelledError, Exception):
                        await periodic_task

        report = await self.save_workspace(held, interim=False)
        return result, report

    # Label & input synchronization

    async def taint(self, call: Call, held: SessionLease, extra: list[int] | None = None) -> list[int]:
        """Record the task tree's context labels plus ``extra`` onto the session BEFORE data enters it."""
        context = await self.core.label_set(call.claims.task_id)
        combined = sorted(set(context) | set(extra or []))
        try:
            labels = await self.store.add_labels(held.session_id, combined)
        except LookupError as exc:
            raise PermissionError("this session was closed") from exc
        held.session["label_ids"] = labels
        held.sandbox["label_ids"] = labels
        held.synced_labels = None
        return labels

    async def record_input(
        self, held: SessionLease, artifact_id: str, name: str, path: str, label_ids: list[int]
    ) -> None:
        held.synced_labels = None
        await self.store.add_input(held.session_id, artifact_id, name, path, label_ids)

    async def sync_reads(self, call: Call, held: SessionLease) -> list[int]:
        """Ensure core's read_log for this task tree contains EVERY label and input that ever entered the session."""
        try:
            missing_labels, missing_inputs, _, state, all_labels = await self.store.unrecorded_with_state(
                held.session_id, call.claims.root_task
            )
        except LookupError as exc:
            raise PermissionError("this session was closed") from exc
        reads: list[dict] = []
        covered: set[int] = set()
        for inp in missing_inputs:
            inp_labels = sorted(set(inp.get("label_ids") or []))
            for idx, lid in enumerate(inp_labels):
                covered.add(lid)
                entry: dict = {"label_id": lid, "object_ref": f"input:{inp['artifact_id']}"}
                if idx == 0:
                    entry["evidence"] = {
                        "kind": "sandbox_cell",
                        "title": f"Session input: {inp['name']}",
                        "artifact_id": inp["artifact_id"],
                        "inputs": [inp.get("path") or inp["name"]],
                        "code": f"# Loaded in this session from {inp['artifact_id']} -> {inp.get('path') or inp['name']}",
                    }
                reads.append(entry)
        for lid in missing_labels:
            if lid not in covered:
                reads.append({"label_id": lid, "object_ref": "derived"})
        if reads:
            await self.core.record_reads(call.claims.task_id, SERVER, reads)
        if missing_labels or missing_inputs:
            await self.store.recorded(
                held.session_id,
                call.claims.root_task,
                missing_labels,
                [i["artifact_id"] for i in missing_inputs],
            )
            fresh = await self.store.session(held.session_id)
            if not fresh or fresh["state"] in ("closing", "closed", "failed"):
                raise PermissionError("this session was closed")
            all_labels = list(fresh["label_ids"])
        elif state in ("closing", "closed", "failed"):
            raise PermissionError("this session was closed")
        held.session["label_ids"] = all_labels
        held.synced_labels = frozenset(all_labels)
        return list(all_labels)

    # Copies between a lead's files and a subagent's

    @asynccontextmanager
    async def _hold_saved(self, session_id: str, task_id: str, tool: str, whose: str) -> AsyncIterator[SavedHold | None]:
        """Keep another session's saved files from being cleaned up meanwhile. None if that session is gone.

        Raises at the end if they weren't kept the whole time, so nothing after the block works with files that may be
        gone."""
        lease = await self.store.hold_saved(session_id, task_id, f"{tool}:source", self.limits.lease_seconds)
        if not lease:
            yield None
            return
        hold = SavedHold()

        async def renew() -> None:
            while not hold.lost:
                await asyncio.sleep(max(1.0, self.limits.lease_seconds / 3.0))
                try:
                    hold.lost = not await self.store.renew(lease["lease_id"], self.limits.lease_seconds)
                except Exception as exc:  # noqa: BLE001
                    log.warning("lease %s was not renewed, trying again: %s", lease["lease_id"], exc)

        renewer = asyncio.create_task(renew())
        try:
            yield hold
            # Asked once more at the end, since a short copy is over before the first renewal.
            if hold.lost or not await self.store.renew(lease["lease_id"], self.limits.lease_seconds):
                raise RuntimeError(f"{whose}'s files were let go before they were all copied; try again")
        finally:
            renewer.cancel()
            with contextlib.suppress(asyncio.CancelledError):
                await renewer
            try:
                await self.store.drop_lease(lease["lease_id"])
            except Exception as exc:  # noqa: BLE001
                log.warning("lease %s was not given back and runs out by itself: %s", lease["lease_id"], exc)

    async def seed_from_parent(self, call: Call, held: SessionLease, paths: list[str]) -> dict:
        """Copy named files, as last saved, from the lead's working folder into this subagent's.

        All of them or none, over whatever the subagent had under the same names. The subagent gets copies of its own, so
        closing either session leaves the other's files alone. It may have them only if its person may see everything that
        ever entered the lead's session, all of which counts as having entered this one before the first byte does.
        """
        sess = held.session
        parent_key = held.scope.get("parent_scope_key")
        if sess["session_kind"] != "sub" or not parent_key:
            raise PermissionError("only a subagent can copy files from its lead's session")
        parent = await self.store.find(parent_key)
        got, parent_id, seq = await self._copy_saved(call, held, parent, paths, "seed_from_parent", "your lead")
        await self.store.set_seed(held.session_id, parent_id, seq)
        sess.update(parent_session_id=parent_id, seed_seq=seq)
        await self._lifecycle(
            sess, "sandbox.seeded", call=call, sandbox_id=held.sandbox_id, parent_session_id=parent_id,
            detail={**got.pop("counts"), "seed_seq": seq},
        )  # fmt: skip
        return {**got, "seed_seq": seq}

    async def copy_from_subagent(self, call: Call, held: SessionLease, task_id: str, paths: list[str], into: str) -> dict:
        """The other way round: copy named files, as last saved, from one of this run's subagents into the lead's folder
        ``into``. The same rules hold, so everything that ever entered the subagent's session counts as having entered the
        lead's."""
        sess = held.session
        if sess["session_kind"] == "sub" or call.claims.task_id != call.claims.root_task:
            raise PermissionError("only a lead can copy files from its subagents")
        source = await self.store.find(f"sub:{task_id}")
        if source and (source["session_kind"], source["root_task_id"]) != ("sub", call.claims.root_task):
            source = None  # one of another run is as good as none
        got, source_id, seq = await self._copy_saved(
            call, held, source, paths, "copy_from_subagent", "that subagent", into=safe_user_path(into)
        )
        await self._lifecycle(
            sess, "sandbox.collected", call=call, sandbox_id=held.sandbox_id,
            detail={**got.pop("counts"), "from_task_id": task_id, "from_session_id": source_id, "save_seq": seq},
        )  # fmt: skip
        return got

    async def _copy_saved(
        self, call: Call, held: SessionLease, parent: dict | None, paths: list[str], tool: str, whose: str, *, into: str = ""
    ) -> tuple[dict, str, int]:
        """What both ways share. ``parent`` is the session the files come from, and ``whose`` it is, as the caller is told.
        Gives the result, that session's id, and the save the files are from."""
        sess = held.session
        if not isinstance(paths, list) or not paths or len(paths) > MAX_SEED_PATHS:
            raise ValueError(f"name between 1 and {MAX_SEED_PATHS} files")
        wanted = list(dict.fromkeys(safe_user_path(str(p)) for p in paths))

        nothing = f"{whose} has no saved files to copy"
        if not parent or (parent["space_id"], parent["epoch"]) != (sess["space_id"], sess["epoch"]):
            raise FileNotFoundError(nothing)
        # Someone may have asked for a fresh start since the lead's last step: then its files are as good as gone.
        [status] = await self.core.check_sandbox_scopes([self._scope_ref(parent)])
        if not status.get("alive") or int(status.get("reset_marker") or 0) > int(parent["reset_marker"] or 0):
            raise FileNotFoundError(nothing)

        async with self._hold_saved(parent["session_id"], call.claims.task_id, tool, whose) as hold:
            info = await self.store.save_info(parent["session_id"]) if hold else None
            # Read after the file list: labels are recorded before data goes in, so these cover every file on the list.
            parent = await self.store.session(parent["session_id"])
            if not info or not parent or parent["state"] not in OPEN:
                raise FileNotFoundError(nothing)
            parent_labels = list(parent["label_ids"])
            scope = await self.core.sandbox_scope(call.claims.task_id, parent_labels)
            if not scope.get("allowed"):
                raise PermissionError(f"{whose}'s session holds data this task may not read")
            missing = [p for p in wanted if not info.snapshot_manifest.get(p)]
            if missing:
                raise FileNotFoundError(f"not among {whose}'s saved files: {', '.join(missing[:10])}")
            # Checked whole before anything counts as read: a damaged record is no reason to label this session.
            specs = [self._seed_spec(p, info.snapshot_manifest[p], whose) for p in wanted]

            await self.taint(call, held, parent_labels)
            await self.store.copy_inputs(parent["session_id"], held.session_id)

            space, epoch = str(sess["space_id"]), int(sess["epoch"])
            copies: dict[str, str] = {}  # content -> where our own copy of it is
            copy_jobs: list[tuple[str, str, str, str, int]] = []  # (path, sha, source_uri, copy_uri, expected_bytes)
            blobs_to_register: list[tuple[str, str, int]] = []
            for spec in specs:
                path, sha = spec["path"], spec["sha256"]
                if sha not in copies:
                    source = self._blob_uri(parent, info.snapshot_manifest[path])
                    copy_uri = self.snapshots.blob_place(space, epoch, held.session_id, sha, nonce=new_blob_nonce())
                    copies[sha] = copy_uri
                    size_b = max(0, spec["bytes"])
                    blobs_to_register.append((sha, copy_uri, size_b))
                    copy_jobs.append((path, sha, source, copy_uri, size_b))
                spec["uri"] = copies[sha]

            if blobs_to_register:
                await self.store.register_blobs(held.session_id, blobs_to_register)

            copy_sem = asyncio.Semaphore(_S3_CONCURRENCY)

            async def _copy_one(path: str, sha: str, source: str, copy_uri: str, expected_bytes: int) -> str:
                async with copy_sem:
                    try:
                        await self._retry(
                            lambda s=source, c=copy_uri, h=sha, b=expected_bytes: self.snapshots.copy(
                                s, c, space, h, b
                            )
                        )
                    except SnapshotMissing as exc:
                        raise FileNotFoundError(f"{path} is no longer in storage") from exc
                    return copy_uri

            copy_tasks = [asyncio.create_task(_copy_one(p, h, s, c, b)) for p, h, s, c, b in copy_jobs]
            try:
                copied_uris = list(await asyncio.gather(*copy_tasks))
            except BaseException:
                for task in copy_tasks:
                    if not task.done():
                        task.cancel()
                await asyncio.gather(*copy_tasks, return_exceptions=True)
                raise
            if copied_uris:
                await self.store.mark_blobs_uploaded(held.session_id, copied_uris)

            still = await self.store.session(parent["session_id"])
            if not still or still["state"] not in OPEN:
                raise FileNotFoundError(nothing)

        if into:
            specs = [{**s, "path": posixpath.normpath(posixpath.join(into, s["path"]))} for s in specs]
        await self._place_all(held, specs)
        report = await self.save_workspace(held, interim=False, own_paths={s["path"] for s in specs})
        labels = await self.sync_reads(call, held)
        size = sum(max(0, s["bytes"]) for s in specs)
        got = {
            "labels": labels,
            "save": report,
            "files": [{"path": s["path"], "bytes": s["bytes"], "sha256": s["sha256"]} for s in specs],
            "counts": {"files": len(specs), "bytes": size, "save_state": report.state},
        }
        return got, parent["session_id"], info.save_seq

    def _seed_spec(self, path: str, meta: object, whose: str) -> dict:
        """One of the source's manifest entries, not yet with an address. Raises if the entry can't be right."""
        spec = None
        if isinstance(meta, dict):
            with contextlib.suppress(KeyError, TypeError, ValueError, OverflowError):
                spec = self._file_spec(path, meta, "")
        if not spec or not SHA256.fullmatch(spec["sha256"]) or (meta.get("bytes") is not None and spec["bytes"] < 0):
            raise ValueError(f"{whose}'s saved record of {path} is damaged; it has to be saved again")
        return spec

    async def _place_all(self, held: SessionLease, specs: list[dict]) -> None:
        """Write every file into ``/work``. If one doesn't make it, take the others out again and raise."""
        placed: list[str] = []
        try:
            placed, gone = await self._place_files(held.handle, specs)
            if not gone:
                return
            problem: Exception = RuntimeError(f"could not copy {', '.join(gone[:10])}; try again")
        except Exception as exc:  # noqa: BLE001
            problem = exc
        try:
            await self._unplace(held, specs, set(placed))
        except Exception as exc:  # noqa: BLE001
            log.warning("session %s may hold part of what it was to copy: %s", held.session_id, exc)
            raise RuntimeError(f"{problem} (some of the files may be in your folder already)") from problem
        raise problem

    async def _unplace(self, held: SessionLease, specs: list[dict], placed: set[str]) -> None:
        """Put back what this session had saved under the names that were written, and delete what is new."""
        info = await self.store.save_info(held.session_id)
        own = info.snapshot_manifest if info else {}
        put_back: list[dict] = []
        delete: list[str] = []
        for spec in specs:
            path = spec["path"]
            if path not in placed:
                # When writing broke off, nobody said how far it got: look for our copy.
                there = await self.backend.hash_work_file(
                    held.handle,
                    path,
                    expected_size=spec["bytes"],
                    expected_mtime_ns=spec["mtime_ns"],
                    max_bytes=self.limits.snapshot_max_file_bytes,
                )
                if not there or there["sha256"] != spec["sha256"]:
                    continue
            if path in own:
                put_back.append(self._file_spec(path, own[path], self._blob_uri(held.session, own[path])))
            else:
                delete.append(path)
        if delete:
            names = " ".join(shlex.quote(f"./{p}") for p in delete)
            r = await self.backend.run(held.handle, f"rm -f -- {names}", timeout=30)
            if r.exit_code != 0:
                raise RuntimeError(r.stderr.strip()[-300:])
        if put_back:
            _, gone = await self._place_files(held.handle, put_back)
            if gone:
                raise RuntimeError(f"no saved copy of {', '.join(gone[:10])}")

    async def session_inputs(self, session_id: str) -> list[dict]:
        return await self.store.all("select * from sandbox_input where session_id = %s order by at", session_id)

    # Persistent Python execution

    async def _recover_dead_cached_sandbox(
        self, call: Call, held: SessionLease, notices: list[str]
    ) -> dict:
        """Replace a sandbox whose pre-call health check was skipped from the 15s cache and turned out dead."""
        held.recovering = True
        try:
            old_sbx, old_handle = held.sandbox_id, held.handle
            template = str(held.sandbox.get("template") or "python")
            self._clear_healthy(old_sbx)
            fresh = await self.store.session(held.session_id) or held.session
            await self.store.lose_sandbox(
                held.session_id,
                self._lost_sandbox_notice(fresh),
                sandbox_id=old_sbx,
            )
            with contextlib.suppress(Exception):
                await self._destroy_box(old_sbx, old_handle)
            sess_after = await self.store.session(held.session_id) or fresh
            new_sess, new_sb, new_lease, new_w, _ = await self._acquire_lease(
                call, held.scope, sess_after, "run", "python", template, allow_cached_health=False
            )
            # Fail closed if a concurrent Reset/Release replaced the session: never re-run a cell
            # inside a fresh unlabeled session without re-establishing labels and inputs.
            if new_sess["session_id"] != held.session_id:
                with contextlib.suppress(Exception):
                    await self.store.give_back(new_lease)
                raise RuntimeError(
                    "This Python session was reset while starting the step; retry to run in the fresh session."
                )
            try:
                new_notice = await self._take_notice(new_sess, call.claims.root_task)
            except BaseException:
                with contextlib.suppress(Exception):
                    await self.store.give_back(new_lease)
                raise
            held.session = new_sess
            held.sandbox = new_sb
            held.lease = new_lease
            held.worker = new_w
            held.notice = new_notice
            held.health_cached = False
            if new_notice:
                notices.append(new_notice)
            if not new_w:
                ws_mark = secrets.token_hex(16)
                await self.backend.write_workspace_mark(held.handle, ws_mark)
                new_w = await self._start_worker(held.sandbox_id, held.handle, gen=1, ws_mark=ws_mark)
                held.worker = new_w
                self._note_healthy(held.sandbox_id)
            return new_w
        finally:
            held.recovering = False

    async def run_python(self, call: Call, held: SessionLease, cell: str, cell_ref: str, code: str, timeout: int) -> dict:
        """Run one cell in the session's long-lived Python worker, saving periodically and at step end."""
        notices: list[str] = [held.notice] if held.notice else []
        w = held.worker or await self.store.worker(held.sandbox_id)
        expected_mark = str((w or {}).get("workspace_mark") or "")
        if not w:
            expected_mark = secrets.token_hex(16)
            await self.backend.write_workspace_mark(held.handle, expected_mark)
            w = await self._start_worker(held.sandbox_id, held.handle, gen=1, ws_mark=expected_mark)
            held.worker = w

        for attempt in range(2):
            try:
                got, save_report = await self.run_with_periodic_save(
                    held,
                    self.worker.run(held.handle, w["control_key"], int(w["generation"]), cell, code, timeout),
                    on_cancel=lambda _w=w: self.worker.interrupt(
                        held.handle, _w["control_key"], int(_w["generation"]), cell
                    ),
                )
                self._note_healthy(held.sandbox_id)
                return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
            except WorkerBusy:
                raise SessionBusy(
                    "This Python session is busy running another step. Wait a moment and try again."
                ) from None
            except (WorkerGone, ExecHandshakeError) as exc:
                self._clear_healthy(held.sandbox_id)
                was_cached = held.health_cached
                held.health_cached = False

                # ONLY auto-recover a cached-health sandbox on attempt 0 when the failure is PROVEN to precede
                # cell handoff (WorkerEnded, WorkerWorkspaceLost, EXIT_NO_WORKER / non-cut WorkerGone, or
                # ExecHandshakeError) — NEVER on WorkerCut or generic mid-stream OSError/ApiException!
                pre_handoff = isinstance(exc, (WorkerEnded, WorkerWorkspaceLost, ExecHandshakeError)) or (
                    isinstance(exc, WorkerGone) and not isinstance(exc, WorkerCut)
                )
                probed_state: str | None = None
                if attempt == 0 and was_cached and pre_handoff:
                    if isinstance(exc, (WorkerEnded, WorkerWorkspaceLost)):
                        is_dead = True
                    else:
                        probed_state, _ = await self._probe_alive_and_mark(held.handle, expected_mark)
                        if probed_state == "unknown":
                            if not await self._handle_unknown_health(held.sandbox_id):
                                raise SessionBusy(
                                    "This Python session is temporarily unreachable; please try again in a moment."
                                ) from None
                            is_dead = True
                        else:
                            is_dead = probed_state != "healthy"
                    if is_dead:
                        w = await self._recover_dead_cached_sandbox(call, held, notices)
                        expected_mark = str((w or {}).get("workspace_mark") or "")
                        # Re-run on the replacement sandbox; any WorkerCut/WorkerGone on attempt 1 flows cleanly
                        # into the normal _after_cut / loss handling below.
                        continue

                if isinstance(exc, (WorkerEnded, WorkerWorkspaceLost)):
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    with contextlib.suppress(Exception):
                        await self._destroy_box(held.sandbox_id, held.handle)
                    raise RuntimeError(  # noqa: TRY004
                        "Sandbox was lost during execution; retry to restore saved files in a clean sandbox"
                    ) from None

                if probed_state is None:
                    probed_state, _ = await self._probe_alive_and_mark(held.handle, expected_mark)
                    if probed_state == "unknown":
                        if not await self._handle_unknown_health(held.sandbox_id):
                            raise SessionBusy(
                                "This Python session is temporarily unreachable; please try again in a moment."
                            ) from None
                        probed_state = "dead"
                if probed_state != "healthy":
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    with contextlib.suppress(Exception):
                        await self._destroy_box(held.sandbox_id, held.handle)
                    raise RuntimeError(
                        "Sandbox was lost during execution; retry to restore saved files in a clean sandbox"
                    ) from None

                if isinstance(exc, ExecHandshakeError):
                    raise SessionBusy(
                        "This Python session is temporarily unreachable; please try again in a moment."
                    ) from None

                gone = exc
                # The step was handed over and no answer came: its files may be half written, so it must not run twice.
                after = await self._after_cut(held.handle, w, cell) if isinstance(gone, WorkerCut) else "not_started"
                if isinstance(after, dict):
                    got, save_report = after, await self.save_workspace(held, interim=False)
                    return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
                # Supervisor died externally while /work and workspace_mark are intact: fresh key/gen, retry once.
                try:
                    w = await self._restart_worker(held.session_id, held.sandbox_id, held.handle, ws_mark=expected_mark)
                    held.worker = w
                except (OSError, RuntimeError, WorkerGone) as exc2:
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    with contextlib.suppress(Exception):
                        await self._destroy_box(held.sandbox_id, held.handle)
                    raise RuntimeError(
                        "Sandbox was lost during execution; retry to restore saved files in a clean sandbox"
                    ) from exc2
                notices.append("Python restarted; variables were lost, files are still there.")
                if after == "started":
                    got = {
                        "exit_code": 1,
                        "died": "connection",
                        "stopped": "connection",
                        "stderr": "Python stopped in the middle of this step, so there is no output. The step may have run in part and was "
                        "not run again. Check the files it writes before you repeat it.",
                    }
                    save_report = await self.save_workspace(held, interim=False)
                    return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
                try:
                    got, save_report = await self.run_with_periodic_save(
                        held,
                        self.worker.run(held.handle, w["control_key"], int(w["generation"]), cell, code, timeout),
                        on_cancel=lambda _w=w: self.worker.interrupt(
                            held.handle, _w["control_key"], int(_w["generation"]), cell
                        ),
                    )
                    self._note_healthy(held.sandbox_id)
                except WorkerCut:
                    after2 = await self._after_cut(held.handle, w, cell)
                    if isinstance(after2, dict):
                        got, save_report = after2, await self.save_workspace(held, interim=False)
                        return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    raise RuntimeError("Python stopped responding; retry to start a clean sandbox") from None
                except (WorkerGone, ExecHandshakeError, OSError) as exc2:
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    raise RuntimeError("Python stopped responding; retry to start a clean sandbox") from exc2
                return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
        raise RuntimeError("Python stopped responding; retry to start a clean sandbox")

    async def _after_cut(self, handle: dict, w: dict, cell: str) -> dict | str:
        """What became of a step whose connection was cut: its reply, or "not_started", or "started" when nobody knows."""
        key, gen = str(w["control_key"]), int(w["generation"])
        deadline = time.monotonic() + GRACE + 20
        poll_delay = 0.05
        while time.monotonic() < deadline:
            try:
                last = await self.worker.last(handle, key, gen)
            except (WorkerUnreachable, ExecHandshakeError):
                await asyncio.sleep(min(0.5, poll_delay * 2.0))
                poll_delay = min(0.25, poll_delay * 1.5)
                continue
            except WorkerGone:
                return "started"  # it went down with the step
            if "last_cell" not in last:
                return "started"  # a supervisor from before this could be asked
            if last["last_cell"] != cell:
                return "not_started"
            if last.get("reply"):
                reply = dict(last["reply"])
                if reply.get("stopped") == "asked":
                    reply["stopped"] = "connection"
                    reply["stderr"] = (
                        str(reply.get("stderr") or "").rstrip()
                        + "\nThe connection to Python was lost, which stopped this step part-way. Variables and files are still there. "
                        "Check what it already did before you repeat it."
                    ).lstrip()
                return reply
            with contextlib.suppress(WorkerGone, WorkerUnreachable, ExecHandshakeError):
                await self.worker.interrupt(handle, key, gen, cell)
            await asyncio.sleep(poll_delay)
            poll_delay = min(0.25, poll_delay * 1.5)
        return "started"

    async def _finish_cell(
        self, call: Call, held: SessionLease, cell_ref: str, code: str, got: dict, save_report: SaveReport, notices: list[str]
    ) -> dict:
        if got.get("lost_before"):
            await self.store.forget_python(held.session_id)
            notices.append("Python restarted; variables were lost, files are still there.")

        died = str(got.get("died") or "")
        stopped = str(got.get("stopped") or "")
        if died:
            await self.store.forget_python(held.session_id)
            if stopped == "memory":
                msg = "Python ran out of memory and restarted; variables were lost, files are still there."
            elif stopped == "time":
                msg = "Python timed out and had to be restarted; variables were lost, files are still there."
            else:
                msg = "Python restarted; variables were lost, files are still there."
            notices.append(msg)
            await self.store.set_notice(held.session_id, msg)
            fresh = await self.store.session(held.session_id)
            if fresh:
                await self.store.notice_seen(held.session_id, call.claims.root_task, int(fresh["notice_seq"]))
        else:
            await self.store.add_cell(held.session_id, cell_ref, call.claims.task_id, code, list(got.get("names") or []))

        dedup_notices = list(dict.fromkeys(n for n in notices if n))
        return {
            "exit_code": int(got.get("exit_code", 1)),
            "stdout": str(got.get("stdout") or ""),
            "stderr": str(got.get("stderr") or ""),
            "result": str(got.get("result") or ""),
            "timed_out": stopped == "time",
            "stopped": stopped,
            "died": died,
            "variables": list(got.get("names") or []),
            "cells": int(got.get("cells") or 0),
            "seconds": float(got.get("seconds") or 0.0),
            "notice": " ".join(dedup_notices),
            "save": save_report,
        }

    # Reset, stop, close

    async def reset(self, call: Call, reason: str = "reset") -> dict | None:
        """Close the caller's current conversation session permanently so the next step starts fresh."""
        async with self.store.one_connection():
            scope = await self.core.sandbox_scope(call.claims.task_id, [])
            if scope.get("session_kind") == "sub":
                raise PermissionError("a subagent's session ends with its task; it can't be reset or released")
            if not scope.get("allowed"):
                existing = await self.store.find(scope["key"])
                if existing and scope.get("revoked"):
                    await self.close_session(existing["session_id"], "revoked")
                raise PermissionError("access changed; this session is closed")
            existing = await self.store.find(scope["key"])
            if not existing:
                return None
            if existing.get("label_ids"):
                recheck = await self.core.sandbox_scope(call.claims.task_id, list(existing["label_ids"]))
                if not recheck.get("allowed"):
                    await self.close_session(existing["session_id"], "access_changed")
                    raise PermissionError("access changed; this session is closed")
            await self.close_session(existing["session_id"], reason)
            return existing

    async def _finish_stop(self, sess: dict, *, force_age: bool = False, already_healthy: bool = False) -> bool:
        """Run a final incremental check on a session in ``state='saving'`` under ``self.holder``, then destroy its sandbox.

        Never destroys the sandbox if the final save check fails (or leaves unsaved files) unless hard age limits require it.
        """
        session_id = sess["session_id"]
        sandbox_id = sess.get("sandbox_id")
        if sess["session_kind"] == "run":
            await self.close_session(session_id, "idle")
            return True
        sb = await self.store.sandbox(sandbox_id) if sandbox_id else None
        handle = sb["handle"] if sb and sb.get("handle") else None
        try:
            if handle and sb:
                health = "healthy" if already_healthy else (await self._sandbox_healthy(sb))[0]
                if health == "unknown":
                    gave_up = await self._handle_unknown_health(sandbox_id)
                    if not gave_up and not force_age:
                        cur = await self.store.session(session_id)
                        if cur and cur["state"] == "saving":
                            await self.store.save_failed(
                                session_id,
                                self.holder,
                                error="sandbox temporarily unreachable",
                                state=str(cur.get("save_state") or "failed"),
                            )
                        return False
                    health = "dead"
                if health == "healthy":
                    report = await self.save_workspace(
                        sess,
                        handle=handle,
                        interim=False,
                        on_progress=self._make_switch_progress(session_id),
                    )
                    if report.state in ("failed", "partial") and not force_age:
                        cur = await self.store.session(session_id)
                        if cur and cur["state"] == "saving":
                            await self.store.save_failed(
                                session_id,
                                self.holder,
                                error=report.error,
                                unsaved=report.unsaved,
                                state=report.state,
                            )
                        return False
                    with contextlib.suppress(Exception):
                        await self.backend.stop_processes(handle)
                else:
                    fresh_lost = await self.store.session(session_id) or sess
                    await self.store.lose_sandbox(
                        session_id,
                        self._lost_sandbox_notice(fresh_lost),
                        sandbox_id=sandbox_id,
                    )
                    if sandbox_id:
                        with contextlib.suppress(Exception):
                            await self._destroy_box(sandbox_id, handle or self.backend.handle_for(sandbox_id))
                    return True
            fresh = await self.store.session(session_id) or sess
            kept = int(fresh.get("snapshot_files") or 0)
            unsaved = list(fresh.get("unsaved_files") or [])
            if kept > 0:
                notice = (
                    "Session resumed after an idle pause; your files were restored, "
                    "but Python restarted so variables were lost."
                )
            else:
                notice = "Session resumed after an idle pause; Python restarted so variables were lost."
            if unsaved:
                notice += f" ({len(unsaved)} file(s) could not be saved: {', '.join(unsaved[:5])}.)"

            old_uri = await self.store.stopped(session_id, self.holder, None, notice)
            if old_uri is None:
                return False
            await self._lifecycle(
                sess, "sandbox.paused", sandbox_id=sandbox_id,
                detail={"files": kept, "unsaved": len(unsaved), "save_seq": int(fresh.get("save_seq") or 0)},
            )  # fmt: skip
            if sandbox_id:
                await self._destroy_box(sandbox_id, handle or self.backend.handle_for(sandbox_id))
            return True
        except Exception as exc:  # noqa: BLE001
            log.warning("idle check for session %s failed: %s", session_id, exc)
            await self.store.save_failed(session_id, self.holder, error=str(exc)[:300])
            return False

    async def close_session(self, session_id: str, reason: str) -> None:
        """Permanently close a session, destroy its sandbox, and delete all saved blobs and manifests."""
        row = await self.store.begin_close(session_id, reason)
        if not row:
            return
        await self._lifecycle(row, "sandbox.closed", sandbox_id=row.get("sandbox_id"), detail={"reason": reason})
        await self._finalize_closed(row)

    async def _finalize_closed(self, row: dict) -> bool:
        """Destroy any attached sandbox and delete every stored object, dropping each DB record ONLY after
        its storage deletion succeeds. Leaves the session in ``closing`` on any delete error so upkeep retries."""
        session_id = row["session_id"]
        sandbox_id = row.get("sandbox_id")
        self._clear_healthy(sandbox_id)
        if sandbox_id:
            sb = await self.store.sandbox(sandbox_id)
            handle = (sb["handle"] if sb and sb.get("handle") else None) or self.backend.handle_for(sandbox_id)
            with contextlib.suppress(Exception):
                await self._destroy_box(sandbox_id, handle)
        uris = await self.store.session_objects(session_id)
        for extra in (row.get("snapshot_uri"), row.get("snapshot_pending")):
            if extra and extra not in uris:
                uris.append(extra)
        deleted, failed = await self.snapshots.delete_many(uris)
        if deleted:
            await self.store.delete_session_objects(session_id, deleted)
        if failed:
            retire_sem = asyncio.Semaphore(_S3_CONCURRENCY)

            async def _retire_one(uri: str) -> None:
                async with retire_sem:
                    with contextlib.suppress(Exception):
                        await self.snapshots.retire(uri)

            await asyncio.gather(*(_retire_one(uri) for uri, _ in failed))
            log.warning(
                "closing session %s (%s): %d object(s) failed to delete and remain queued for retry",
                session_id,
                row.get("close_reason") or "",
                len(failed),
            )
            return False
        return await self.store.closed(session_id)

    async def _destroy_box(self, sandbox_id: str, handle: dict, *, call: Call | None = None) -> bool:
        """Destroy an unowned sandbox. Returns False if an active session owns it; never marks released on failure."""
        self._clear_healthy(sandbox_id)
        if not await self.store.stopping(sandbox_id):
            return False
        await self.backend.destroy(handle)
        await self.store.released(sandbox_id)
        # A sandbox from the warm pool that nobody used belongs to no task, so there is nothing to tell core.
        used_by = None
        with contextlib.suppress(Exception):
            used_by = await self.store.last_session_of(sandbox_id)
        if used_by:
            await self._lifecycle(used_by, "sandbox.destroyed", call=call, sandbox_id=sandbox_id)
        return True

    # Periodic upkeep, heartbeat, garbage collection, & warm pool

    async def _retire_dead_worker(self, lw: LiveWorker) -> None:
        self._clear_healthy(lw.sandbox_id)
        if lw.session_id:
            notice = self._lost_sandbox_notice(
                {
                    "snapshot_uri": lw.snapshot_uri,
                    "snapshot_sha": lw.snapshot_sha,
                    "snapshot_files": lw.snapshot_files,
                }
            )
            await self.store.lose_sandbox(lw.session_id, notice, sandbox_id=lw.sandbox_id)
        with contextlib.suppress(Exception):
            await self._destroy_box(lw.sandbox_id, lw.handle)

    async def heartbeat_once(self) -> dict:
        """Ping EVERY live sandbox supervisor (idle, busy/leased, background jobs, restoring, saving, warm pool).

        Runs without ``_UPKEEP_LOCK`` so a slow or briefly stuck upkeep round can never starve heartbeats.
        """
        summary: dict = {"pinged": 0, "lost": [], "destroyed": [], "errors": [], "healthy_ids": set(), "unknown_ids": set()}
        workers = await self.store.all_live_workers()
        if not workers:
            return summary
        sem = asyncio.Semaphore(16)

        async def _retire_unknown(lw: LiveWorker, reason: str) -> None:
            gave_up = await self._handle_unknown_health(lw.sandbox_id)
            if gave_up:
                await self._retire_dead_worker(lw)
                if lw.session_id:
                    summary["lost"].append(lw.session_id)
                else:
                    summary["destroyed"].append(lw.sandbox_id)
            else:
                summary["unknown_ids"].add(lw.sandbox_id)
                summary["errors"].append(f"hb:{lw.sandbox_id}:{reason}")

        async def _one(lw: LiveWorker) -> None:
            if not self.backend.owns(lw.handle):
                return
            async with sem:
                try:
                    alive = await self._probe_bool(lambda: self.backend.alive(lw.handle))
                    if alive is False:
                        await self._retire_dead_worker(lw)
                        if lw.session_id:
                            summary["lost"].append(lw.session_id)
                        else:
                            summary["destroyed"].append(lw.sandbox_id)
                        return
                    if alive is None:
                        await _retire_unknown(lw, "alive_unknown")
                        return
                    pong = await self.worker.ping(lw.handle, lw.control_key, lw.generation, wait=5)
                    if lw.workspace_mark and not pong.get("mark_ok", True):
                        await self._retire_dead_worker(lw)
                        if lw.session_id:
                            summary["lost"].append(lw.session_id)
                        else:
                            summary["destroyed"].append(lw.sandbox_id)
                        return
                    if lw.unreachable_since is not None:
                        await self.store.clear_unreachable(lw.sandbox_id)
                    self._note_healthy(lw.sandbox_id)
                    summary["healthy_ids"].add(lw.sandbox_id)
                    summary["pinged"] += 1
                except WorkerEnded:
                    await self._retire_dead_worker(lw)
                    if lw.session_id:
                        summary["lost"].append(lw.session_id)
                    else:
                        summary["destroyed"].append(lw.sandbox_id)
                except WorkerGone:
                    if not lw.session_id:
                        await self._retire_dead_worker(lw)
                        summary["destroyed"].append(lw.sandbox_id)
                    else:
                        mark_ok = await self._probe_bool(
                            lambda: self.backend.check_workspace_mark(lw.handle, lw.workspace_mark)
                        )
                        if mark_ok is False:
                            await self._retire_dead_worker(lw)
                            summary["lost"].append(lw.session_id)
                        elif mark_ok is None:
                            await _retire_unknown(lw, "mark_unknown")
                        else:
                            if lw.unreachable_since is not None:
                                await self.store.clear_unreachable(lw.sandbox_id)
                            self._note_healthy(lw.sandbox_id)
                            summary["healthy_ids"].add(lw.sandbox_id)
                except (WorkerUnreachable, Exception) as exc:  # noqa: BLE001
                    await _retire_unknown(lw, str(exc))

        await asyncio.gather(*(_one(lw) for lw in workers))
        return summary

    async def heartbeat_loop(self) -> None:
        """Dedicated background heartbeat loop independent of upkeep_loop and _UPKEEP_LOCK."""
        while True:
            interval = min(20.0, max(0.2, float(self.limits.supervisor_quiet_seconds) / 4.0))
            try:
                await self.heartbeat_once()
            except asyncio.CancelledError:
                raise
            except Exception as exc:  # noqa: BLE001
                log.warning("heartbeat round failed: %s", exc)
            await asyncio.sleep(interval)

    async def _refill_warm_pool(self) -> tuple[list[str], list[str]]:
        """Create clean warm sandboxes up to ``limits.pool_size`` (serialized globally via Postgres)."""
        warmed: list[str] = []
        errors: list[str] = []
        for _ in range(max(0, self.limits.pool_size)):
            if self.limits.pool_size <= 0:
                break
            box = await self.store.reserve_clean(self.backend.name, "python", self.limits)
            if not box:
                break
            sbid = box["sandbox_id"]
            handle: dict | None = None
            try:
                handle = await self.backend.create(sbid, box["template"])
                ws_mark = secrets.token_hex(16)
                await self.backend.write_workspace_mark(handle, ws_mark)
                await self._start_worker(sbid, handle, gen=1, ws_mark=ws_mark)
                if self.limits.pool_size > 0 and await self.store.created(sbid, handle, ready=True):
                    self._note_healthy(sbid)
                    warmed.append(sbid)
                else:
                    await self._destroy_box(sbid, handle)
            except Exception as exc:  # noqa: BLE001
                errors.append(f"warm:{sbid}:{exc}")
                with contextlib.suppress(Exception):
                    await self._destroy_box(sbid, handle or self.backend.handle_for(sbid))
                break
        return warmed, errors

    def _trigger_warm_refill(self) -> None:
        """Schedule an immediate background warm-pool refill when a warm sandbox is claimed."""
        if self.limits.pool_size <= 0:
            return
        if self._refill_task is not None and not self._refill_task.done():
            return

        async def _run() -> None:
            try:
                async with self.store.one_connection():
                    await self._refill_warm_pool()
            except asyncio.CancelledError:
                raise
            except Exception as exc:  # noqa: BLE001
                log.warning("background warm-pool refill failed: %s", exc)

        self._refill_task = asyncio.create_task(_run())

    async def upkeep_once(self) -> dict:
        """One clean-up, blob/manifest GC, liveness check, and warm-pool pass (one replica at a time)."""
        summary: dict = {
            "skipped": False,
            "closed_scopes": [],
            "stopped_idle": [],
            "expired": [],
            "destroyed": [],
            "warmed": [],
            "lost": [],
            "gc_blobs": [],
            "gc_manifests": [],
            "reported": 0,
            "errors": [],
        }
        async with self.store.only_one() as mine:
            if not mine:
                summary["skipped"] = True
                return summary
            async with self.store.one_connection():
                await self.store.drop_dead_leases()

                # 0. Heartbeat every live supervisor (idle, busy, background jobs, restoring, saving, warm pool).
                hb = await self.heartbeat_once()
                hb_healthy: set[str] = set(hb.get("healthy_ids") or ())
                hb_unknown: set[str] = set(hb.get("unknown_ids") or ())
                summary["lost"].extend(hb["lost"])
                summary["destroyed"].extend(hb["destroyed"])
                summary["errors"].extend(hb["errors"])

                # 1. Recover stuck starting/saving transitions after a replica crash.
                for sess in await self.store.stuck_switches():
                    try:
                        pending_uri = sess.get("snapshot_pending")
                        if pending_uri:
                            try:
                                await self.snapshots.delete(pending_uri)
                            except Exception:  # noqa: BLE001
                                with contextlib.suppress(Exception):
                                    await self.snapshots.retire(pending_uri)
                                await self.store.register_manifest(sess["session_id"], pending_uri, 0)
                        if sess["state"] == "saving" and sess.get("sandbox_id"):
                            sbid_stuck = str(sess["sandbox_id"])
                            if sbid_stuck in hb_healthy:
                                health = "healthy"
                            elif sbid_stuck in hb_unknown:
                                health = "unknown"
                            else:
                                sb = await self.store.sandbox(sbid_stuck)
                                health = (await self._sandbox_healthy(sb))[0] if (sb and sb.get("handle")) else "dead"
                            if health == "healthy" or (
                                health == "unknown"
                                and (sbid_stuck in hb_unknown or not await self._handle_unknown_health(sbid_stuck))
                            ):
                                await self.store.save_failed(
                                    sess["session_id"],
                                    str(sess.get("switch_by") or ""),
                                    error="previous save timed out",
                                    state=str(sess.get("save_state") or "failed"),
                                )
                                continue
                        await self.store.lose_sandbox(
                            sess["session_id"],
                            self._lost_sandbox_notice(sess),
                            sandbox_id=sess.get("sandbox_id"),
                        )
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"stuck:{sess['session_id']}:{exc}")

                # 2. Finish any sessions stuck in 'closing'.
                for row in await self.store.half_closed():
                    try:
                        await self._finalize_closed(row)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"closing:{row['session_id']}:{exc}")

                # 2b. Tell core what it couldn't be told at the time, before this round adds to it.
                try:
                    summary["reported"] = await self._report_waiting()
                except Exception as exc:  # noqa: BLE001
                    summary["errors"].append(f"audit:{exc!r}")

                # 3. Ask core which open sessions are still alive / not reset.
                open_rows = await self.store.open_sessions()
                for i in range(0, len(open_rows), 200):
                    batch = open_rows[i : i + 200]
                    try:
                        checked = await self.core.check_sandbox_scopes([self._scope_ref(r) for r in batch])
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"scopes:{exc}")
                        break
                    for sess, status in zip(batch, checked, strict=False):
                        if not status.get("alive"):
                            await self.close_session(sess["session_id"], "ended")
                            summary["closed_scopes"].append(sess["session_id"])
                        elif int(status.get("reset_marker") or 0) > int(sess.get("reset_marker") or 0):
                            await self.close_session(sess["session_id"], "reset")
                            summary["closed_scopes"].append(sess["session_id"])
                        elif status.get("running") is False and sess["state"] != "stopped":
                            try:
                                if await self._put_away(sess):
                                    summary["stopped_idle"].append(sess["session_id"])
                            except Exception as exc:  # noqa: BLE001
                                summary["errors"].append(f"ended:{sess['session_id']}:{exc}")

                # 4. Detect dead/evicted sandboxes on running sessions and save files produced by background jobs.
                #    Skip re-probing sandboxes already checked by heartbeat_once() in step 0 of this tick.
                for sess in await self.store.running_unleased():
                    sid = sess["session_id"]
                    sbid = str(sess.get("sandbox_id") or "")
                    handle = sess.get("handle") or {}
                    try:
                        if sbid and sbid in hb_unknown:
                            continue
                        if not (sbid and sbid in hb_healthy):
                            health, _ = await self._sandbox_healthy(
                                {
                                    "sandbox_id": sbid or None,
                                    "handle": handle,
                                    "workspace_mark": sess.get("workspace_mark") or "",
                                }
                            )
                            if health == "unknown":
                                if not await self._handle_unknown_health(sbid or None):
                                    summary["errors"].append(f"liveness:{sid}:unknown")
                                    continue
                                health = "dead"
                            if health != "healthy":
                                if await self.store.lose_sandbox(
                                    sid, self._lost_sandbox_notice(sess), sandbox_id=sbid or None
                                ):
                                    if sbid:
                                        with contextlib.suppress(Exception):
                                            await self._destroy_box(sbid, handle or self.backend.handle_for(sbid))
                                    summary["lost"].append(sid)
                                continue
                            if sbid:
                                hb_healthy.add(sbid)
                        if sess.get("has_jobs"):
                            running = await self.backend.jobs_running(handle)
                            if running != bool(sess.get("has_jobs")):
                                await self.store.set_jobs(sid, running)
                            await self.save_workspace(sess, handle=handle, interim=running)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"liveness:{sid}:{exc}")

                # 5. Stop idle or over-age running sessions.
                for sess in await self.store.unused(self.limits):
                    sid = sess["session_id"]
                    sbid = str(sess.get("sandbox_id") or "")
                    try:
                        if sess["session_kind"] == "run":
                            await self.close_session(sid, "idle")
                            summary["stopped_idle"].append(sid)
                            continue
                        sb = await self.store.sandbox(sbid) if sbid else None
                        if sb and sb.get("handle") and not sess.get("too_old") and not sess.get("job_over"):
                            running = await self.backend.jobs_running(sb["handle"])
                            if running != bool(sess.get("has_jobs")):
                                await self.store.set_jobs(sid, running)
                            if running:
                                continue
                        claimed = await self.store.begin_stop(sid, self.holder, self.limits.switch_seconds)
                        if claimed and await self._finish_stop(
                            claimed, force_age=bool(sess.get("too_old")), already_healthy=(sbid in hb_healthy)
                        ):
                            summary["stopped_idle"].append(sid)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"idle:{sid}:{exc}")

                # 6. Expire stopped sessions past retention_days (deletes all blobs and manifests).
                for sess in await self.store.expired(self.limits):
                    try:
                        await self.close_session(sess["session_id"], "expired")
                        summary["expired"].append(sess["session_id"])
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"expired:{sess['session_id']}:{exc}")

                # 7. Legacy sandboxes without a session row (pre-0003).
                for sb in await self.store.without_session():
                    try:
                        if sb.get("space_id") is not None and sb.get("epoch") is not None:
                            ep = await self.core.epoch(sb["space_id"], sb["epoch"], max_age=0)
                            if ep.ended:
                                await self._destroy_box(
                                    sb["sandbox_id"], sb.get("handle") or self.backend.handle_for(sb["sandbox_id"])
                                )
                                summary["destroyed"].append(sb["sandbox_id"])
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"legacy:{sb['sandbox_id']}:{exc}")

                # 8. Destroy surplus clean warm sandboxes and any stopping/stale sandboxes.
                seen_destroy: set[str] = set()
                for sb in [*(await self.store.surplus_clean(self.limits)), *(await self.store.to_destroy(self.limits))]:
                    sbid = sb["sandbox_id"]
                    if sbid in seen_destroy:
                        continue
                    seen_destroy.add(sbid)
                    try:
                        handle = sb.get("handle") or self.backend.handle_for(sbid)
                        if await self._destroy_box(sbid, handle):
                            summary["destroyed"].append(sbid)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"destroy:{sbid}:{exc}")

                # 9. Garbage-collect unreferenced blobs and superseded/uncommitted manifests past grace window (batched).
                try:
                    gc_blobs = await self.store.claim_gc_blobs(self.limits.blob_gc_seconds)
                    if gc_blobs:
                        blob_by_uri = {b.uri: b for b in gc_blobs}
                        del_uris, fail_blobs = await self.snapshots.delete_many([b.uri for b in gc_blobs])
                        if del_uris:
                            await self.store.delete_blob_records([(blob_by_uri[u].session_id, u) for u in del_uris])
                            summary["gc_blobs"].extend(blob_by_uri[u].sha256 for u in del_uris)
                        if fail_blobs:
                            retire_sem = asyncio.Semaphore(_S3_CONCURRENCY)

                            async def _retire_blob(u: str, exc: Exception) -> None:
                                async with retire_sem:
                                    with contextlib.suppress(Exception):
                                        await self.snapshots.retire(u)
                                b_rec = blob_by_uri[u]
                                summary["errors"].append(f"gc_blob:{b_rec.sha256[:12]}:{exc}")

                            await asyncio.gather(*(_retire_blob(u, exc) for u, exc in fail_blobs))
                except Exception as exc:  # noqa: BLE001
                    summary["errors"].append(f"gc_blobs:{exc}")

                try:
                    gc_mans = await self.store.gc_manifests(self.limits.blob_gc_seconds)
                    if gc_mans:
                        man_by_uri = {m.uri: m for m in gc_mans}
                        del_m_uris, fail_mans = await self.snapshots.delete_many([m.uri for m in gc_mans])
                        if del_m_uris:
                            await self.store.delete_manifest_records([(man_by_uri[u].session_id, u) for u in del_m_uris])
                            summary["gc_manifests"].extend(del_m_uris)
                        if fail_mans:
                            retire_sem = asyncio.Semaphore(_S3_CONCURRENCY)

                            async def _retire_man(u: str, exc: Exception) -> None:
                                async with retire_sem:
                                    with contextlib.suppress(Exception):
                                        await self.snapshots.retire(u)
                                summary["errors"].append(f"gc_manifest:{exc}")

                            await asyncio.gather(*(_retire_man(u, exc) for u, exc in fail_mans))
                except Exception as exc:  # noqa: BLE001
                    summary["errors"].append(f"gc_manifests:{exc}")

                # 10. Refill the clean warm pool.
                warmed, warm_errs = await self._refill_warm_pool()
                summary["warmed"].extend(warmed)
                summary["errors"].extend(warm_errs)
        return summary

    async def sweep_leftovers(self) -> list[str]:
        """Destroy any backend sandboxes (folders, containers, claims) not tracked as live in Postgres."""
        swept: list[str] = []
        async with self.store.only_one() as mine:
            if not mine:
                return swept
            async with self.store.one_connection():
                live = await self.store.live_sandbox_ids()
                for sbx_id, handle in await self.backend.list_sandboxes():
                    if sbx_id in live:
                        continue
                    try:
                        await self.backend.destroy(handle)
                        swept.append(sbx_id)
                    except Exception as exc:  # noqa: BLE001
                        log.warning("leftover sweep failed for %s: %s", sbx_id, exc)
        return swept

    async def upkeep_loop(self) -> None:
        try:
            await self.sweep_leftovers()
        except asyncio.CancelledError:
            raise
        except Exception as exc:  # noqa: BLE001
            log.warning("startup leftover sweep failed: %s", exc)
        while True:
            try:
                await self.upkeep_once()
            except asyncio.CancelledError:
                raise
            except Exception as exc:  # noqa: BLE001
                log.warning("upkeep round failed: %s", exc)
            await asyncio.sleep(max(0.2, self.limits.upkeep_seconds))
