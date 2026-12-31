from __future__ import annotations

import asyncio
import contextlib
import logging
import secrets
import time
from collections.abc import Awaitable, Callable

from conclave_mcp_kit.guard import Call

from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.worker import WorkerEnded, WorkerGone, WorkerUnreachable

log = logging.getLogger("conclave.sandbox.sessions")


class SandboxHealth:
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

    async def _probe_bool(self, fn: Callable[[], Awaitable[bool]], *, retries: int = 2) -> bool | None:
        """Ask a yes/no backend health question, retrying transient errors; return None when still unknown."""
        attempts = max(1, retries + 1)
        for attempt in range(attempts):
            try:
                return bool(await fn())
            except Exception as exc:
                log.debug("sandbox health probe attempt %d/%d failed: %s", attempt + 1, attempts, exc)
                if attempt + 1 < attempts:
                    await asyncio.sleep(self._health_retry_delay * (2**attempt))
        return None

    async def _probe_alive_and_mark(
        self, handle: dict, expected_mark: str, *, retries: int = 2
    ) -> tuple[str, str]:
        """Tri-state liveness + workspace mark probe: ('healthy' | 'dead' | 'unknown', reason)."""
        alive = await self._probe_bool(lambda: self.backend.alive(handle), retries=retries)
        if alive is False:
            return "dead", "dead"
        if alive is None:
            return "unknown", "alive_err"
        mark_ok = await self._probe_bool(
            lambda: self.backend.check_workspace_mark(handle, expected_mark), retries=retries
        )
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
        need_clear_unreachable = bool(sbid) and (
            "unreachable_since" not in sb or sb.get("unreachable_since") is not None
        )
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
                except (WorkerUnreachable, Exception) as exc:
                    log.debug(
                        "sandbox ping attempt %d/2 failed transiently for %s: %s", attempt + 1, sbid, exc
                    )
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

    async def _recover_dead_cached_sandbox(self, call: Call, held: SessionLease, notices: list[str]) -> dict:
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
