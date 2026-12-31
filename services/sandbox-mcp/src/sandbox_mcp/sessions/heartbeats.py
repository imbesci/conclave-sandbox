from __future__ import annotations

import asyncio
import logging

from sandbox_mcp.store.models import LiveWorker
from sandbox_mcp.worker import WorkerEnded, WorkerGone, WorkerUnreachable

log = logging.getLogger("conclave.sandbox.sessions")


class Heartbeats:
    async def heartbeat_once(self) -> dict:
        """Ping EVERY live sandbox supervisor (idle, busy/leased, background jobs, restoring, saving, warm pool).

        Runs without ``_UPKEEP_LOCK`` so a slow or briefly stuck upkeep round can never starve heartbeats.
        """
        summary: dict = {
            "pinged": 0,
            "lost": [],
            "destroyed": [],
            "errors": [],
            "healthy_ids": set(),
            "unknown_ids": set(),
        }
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
                except (WorkerUnreachable, Exception) as exc:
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
            except Exception as exc:
                log.warning("heartbeat round failed: %s", exc)
            await asyncio.sleep(interval)
