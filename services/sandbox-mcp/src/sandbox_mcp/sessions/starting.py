from __future__ import annotations

import asyncio
import contextlib
import logging
import secrets
import time
from collections.abc import Awaitable, Callable

from conclave_mcp_kit.guard import Call

from sandbox_mcp.sessions.errors import _WarmSandboxDead
from sandbox_mcp.snapshots.digests import SnapshotMissing

log = logging.getLogger("conclave.sandbox.sessions")


class SandboxStarting:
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
        except Exception as exc:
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

    async def _claim_warm_worker(
        self, sess: dict, box: dict, call: Call | None, sandbox_id, handle: dict | None
    ) -> dict | None:
        w = await self.store.worker(sandbox_id)
        health, why = await self._sandbox_healthy(box, worker=w)
        if health != "healthy":
            raise _WarmSandboxDead(f"warm sandbox unavailable ({why})")
        assert handle is not None
        await self._lifecycle(
            sess,
            "sandbox.claimed",
            call=call,
            sandbox_id=sandbox_id,
            detail={"template": box["template"], "backend": box["backend"]},
        )
        ws_mark = str((w or {}).get("workspace_mark") or "")
        if not ws_mark:
            ws_mark = secrets.token_hex(16)
            await self.backend.write_workspace_mark(handle, ws_mark)
            if w:
                await self.store.set_workspace_mark(sandbox_id, ws_mark)
        if not w:
            w = await self._start_worker(sandbox_id, handle, gen=1, ws_mark=ws_mark)
        self._note_healthy(sandbox_id)
        self._trigger_warm_refill()
        return w

    async def _restore_saved_work(self, sess: dict, session_id, handle: dict | None, w: dict | None) -> None:
        if sess.get("snapshot_uri") and sess.get("snapshot_sha"):
            on_progress = self._make_switch_progress(session_id)

            async def _ping_restore() -> None:
                tick = min(20.0, max(0.2, float(self.limits.supervisor_quiet_seconds) / 4.0))
                while True:
                    await asyncio.sleep(tick)
                    if w and handle:
                        with contextlib.suppress(Exception):
                            await self.worker.ping(
                                handle, str(w["control_key"]), int(w["generation"]), wait=5
                            )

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
                            shown = ", ".join(missing[:8]) + (
                                f" (+{len(missing) - 8} more)" if len(missing) > 8 else ""
                            )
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
                    sess,
                    "sandbox.created",
                    call=call,
                    sandbox_id=sandbox_id,
                    detail={"template": box["template"], "backend": box["backend"]},
                )
                w = await self._start_worker(sandbox_id, handle, gen=1, ws_mark=ws_mark)
                self._note_healthy(sandbox_id)
            else:
                w = await self._claim_warm_worker(sess, box, call, sandbox_id, handle)

            await self._restore_saved_work(sess, session_id, handle, w)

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
