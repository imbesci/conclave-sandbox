from __future__ import annotations

import asyncio
import contextlib
import logging
from collections.abc import Awaitable, Callable

from sandbox_mcp.sessions.models import SaveReport, SessionLease
from sandbox_mcp.sessions.settings import T
from sandbox_mcp.worker import WorkerGone

log = logging.getLogger("conclave.sandbox.sessions")

_LAST_SAVE_SECONDS = 15.0


class PeriodicSaves:
    async def run_with_periodic_save(
        self,
        held: SessionLease,
        coro: Awaitable[T],
        *,
        on_cancel: Callable[[], Awaitable[object]] | None = None,
    ) -> tuple[T, SaveReport]:
        """Run ``coro`` while periodically saving completed files, then ALWAYS run a final save pass before returning."""
        stop = asyncio.Event()
        saves = asyncio.create_task(self._save_until(held, stop))

        async def stop_now() -> None:
            stop.set()
            saves.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await saves

        try:
            result = await coro
        except asyncio.CancelledError:
            await stop_now()
            if on_cancel is not None:
                with contextlib.suppress(Exception):
                    await asyncio.shield(asyncio.wait_for(on_cancel(), timeout=5.0))
                await asyncio.sleep(0.1)
            with contextlib.suppress(Exception):
                if await self.backend.alive(held.handle):
                    last_save = asyncio.wait_for(self.save_workspace(held), timeout=_LAST_SAVE_SECONDS)
                    await asyncio.shield(last_save)
            raise
        except WorkerGone:
            await stop_now()
            raise
        except Exception:
            await stop_now()
            with contextlib.suppress(Exception):
                if await self.backend.alive(held.handle):
                    await self.save_workspace(held)
            raise

        stop.set()
        try:
            await asyncio.wait_for(saves, timeout=_LAST_SAVE_SECONDS)
        except (asyncio.CancelledError, Exception):
            await stop_now()
        return result, await self.save_workspace(held)

    async def _save_until(self, held: SessionLease, stop: asyncio.Event) -> None:
        interval = max(0.1, float(self.limits.save_interval_seconds))
        while True:
            with contextlib.suppress(TimeoutError):
                await asyncio.wait_for(stop.wait(), timeout=interval)
            if stop.is_set():
                return
            try:
                await self.save_workspace(held, interim=True)
            except Exception as exc:
                log.warning("periodic save for %s failed: %s", held.session_id, exc)
