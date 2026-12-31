from __future__ import annotations

import asyncio
import contextlib
import logging
import time
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager

from conclave_mcp_kit.guard import Call

from sandbox_mcp.sessions.errors import SessionBusy, _WarmSandboxDead
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.worker import WorkerEnded, WorkerGone

log = logging.getLogger("conclave.sandbox.sessions")


class Leasing:
    async def _resolve_scope(self, call: Call, template: str = "python") -> tuple[dict, dict]:
        """Ask core which session this task belongs to, enforce reset markers and live label entitlements.

        Fails closed: if the requester lost access to any label in the session or the epoch was revoked, the session
        is closed permanently before refusing.
        """
        task_id = call.claims.task_id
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
                scope = await self.core.sandbox_scope(task_id, [])
                checked_labels = set()

        if scope.get("revoked"):
            if existing:
                await self.close_session(existing["session_id"], "revoked")
            raise PermissionError("access changed; this session is closed")
        if not scope.get("running"):
            if existing and existing["session_kind"] == "run":
                await self.close_session(existing["session_id"], "ended")
            raise PermissionError("task is no longer running")

        if existing and int(scope.get("reset_marker") or 0) > int(existing.get("reset_marker") or 0):
            await self.close_session(existing["session_id"], "reset")
            existing = None
            if checked_labels:
                scope = await self.core.sandbox_scope(task_id, [])
                checked_labels = set()

        if not scope.get("allowed"):
            if existing:
                await self.close_session(existing["session_id"], "access_changed")
            raise PermissionError("access changed; this session is closed")

        if existing and existing.get("label_ids") and not set(existing["label_ids"]).issubset(checked_labels):
            recheck = await self.core.sandbox_scope(task_id, list(existing["label_ids"]))
            if not recheck.get("allowed"):
                await self.close_session(
                    existing["session_id"], "revoked" if recheck.get("revoked") else "access_changed"
                )
                raise PermissionError("access changed; this session is closed")
            if int(recheck.get("reset_marker") or 0) > int(existing.get("reset_marker") or 0):
                await self.close_session(existing["session_id"], "reset")
                existing = None
            scope = recheck

        sess = existing or await self.store.open_session(scope, template)
        if sess.pop("opened", False):
            await self._lifecycle(sess, "session.opened", call=call, detail={"template": template})
        if sess.get("label_ids") and existing is None:
            recheck = await self.core.sandbox_scope(task_id, list(sess["label_ids"]))
            if not recheck.get("allowed"):
                await self.close_session(
                    sess["session_id"], "revoked" if recheck.get("revoked") else "access_changed"
                )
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
                        if held.recovering or str(held.lease["lease_id"]) != lease_id:
                            w = held.worker
                            w_sbid = held.sandbox_id
                            worker_dead_sbid = None
                            last_renew = 0.0
                            continue
                        return
                    last_renew = now
                except Exception as exc:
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
                worker_dead_sbid = sandbox_id
                if held.recovering or held.sandbox_id != sandbox_id:
                    w = held.worker
                    w_sbid = held.sandbox_id
                    worker_dead_sbid = None
                continue
            except WorkerGone:
                w = None
                if held.sandbox_id == sandbox_id:
                    held.worker = None
            except Exception as exc:
                log.debug("lease heartbeat ping for %s failed transiently: %s", sandbox_id, exc)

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
                            expected_mark = str((worker or {}).get("workspace_mark") or "")
                            mark_ok = await self._probe_bool(
                                lambda h=sb["handle"], m=expected_mark: self.backend.check_workspace_mark(
                                    h, m
                                )
                            )
                            if mark_ok is True:
                                return fresh, sb, lease, worker, False
                            health = "unknown" if mark_ok is None else "dead"
                            self._clear_healthy(sbid)
                        elif allow_cached_health:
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
                                sb["sandbox_id"],
                                sb.get("handle") or self.backend.handle_for(sb["sandbox_id"]),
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

            fresh = await self.store.session(sess["session_id"])
            if not fresh or fresh["state"] in ("closing", "closed", "failed"):
                scope, sess = await self._resolve_scope(call, template=template)
                wait_delay = 0.025
                continue
            sess = fresh

            if sess["state"] in ("starting", "saving"):
                if time.monotonic() >= queue_deadline:
                    raise SessionBusy(
                        "This Python session is still starting up. Please try again in a moment."
                    )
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
                    victim = (
                        None
                        if info.get("own_run")
                        else await self.store.pick_idle(
                            scope["requested_by"],
                            full,
                            self.holder,
                            self.limits,
                            exclude_root_task_id=sess["root_task_id"] if sub else None,
                            exclude_scope_key=scope.get("parent_scope_key") if sub else None,
                        )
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
                wait_delay = 0.025
                try:
                    await self._bring_up(sess, info, call=call)
                except _WarmSandboxDead:
                    sess = await self.store.session(sess["session_id"]) or sess
                continue

            await asyncio.sleep(wait_delay)
            wait_delay = min(0.25, wait_delay * 1.5)
