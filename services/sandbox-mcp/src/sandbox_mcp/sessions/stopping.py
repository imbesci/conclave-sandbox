from __future__ import annotations

import asyncio
import contextlib
import logging

from conclave_mcp_kit.guard import Call

from sandbox_mcp.sessions.settings import _S3_CONCURRENCY
from sandbox_mcp.store.models import LiveWorker

log = logging.getLogger("conclave.sandbox.sessions")


class SessionStopping:
    async def reset(self, call: Call, reason: str = "reset") -> dict | None:
        """Close the caller's current conversation session permanently so the next step starts fresh."""
        async with self.store.one_connection():
            scope = await self.core.sandbox_scope(call.claims.task_id, [])
            if scope.get("session_kind") == "sub":
                raise PermissionError(
                    "a subagent's session ends with its task; it can't be reset or released"
                )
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

    async def _finish_stop(
        self, sess: dict, *, force_age: bool = False, already_healthy: bool = False
    ) -> bool:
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
                sess,
                "sandbox.paused",
                sandbox_id=sandbox_id,
                detail={"files": kept, "unsaved": len(unsaved), "save_seq": int(fresh.get("save_seq") or 0)},
            )
            if sandbox_id:
                await self._destroy_box(sandbox_id, handle or self.backend.handle_for(sandbox_id))
            return True
        except Exception as exc:
            log.warning("idle check for session %s failed: %s", session_id, exc)
            await self.store.save_failed(session_id, self.holder, error=str(exc)[:300])
            return False

    async def close_session(self, session_id: str, reason: str) -> None:
        """Permanently close a session, destroy its sandbox, and delete all saved blobs and manifests."""
        row = await self.store.begin_close(session_id, reason)
        if not row:
            return
        await self._lifecycle(
            row, "sandbox.closed", sandbox_id=row.get("sandbox_id"), detail={"reason": reason}
        )
        await self._finalize_closed(row)

    async def _finalize_closed(self, row: dict) -> bool:
        """Destroy any attached sandbox and delete every stored object, dropping each DB record ONLY after
        its storage deletion succeeds. Leaves the session in ``closing`` on any delete error so upkeep retries."""
        session_id = row["session_id"]
        sandbox_id = row.get("sandbox_id")
        self._clear_healthy(sandbox_id)
        if sandbox_id:
            sb = await self.store.sandbox(sandbox_id)
            handle = (sb["handle"] if sb and sb.get("handle") else None) or self.backend.handle_for(
                sandbox_id
            )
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
        used_by = None
        with contextlib.suppress(Exception):
            used_by = await self.store.last_session_of(sandbox_id)
        if used_by:
            await self._lifecycle(used_by, "sandbox.destroyed", call=call, sandbox_id=sandbox_id)
        return True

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
