from __future__ import annotations

import asyncio
import contextlib
import logging
import secrets

log = logging.getLogger("conclave.sandbox.sessions")


class WarmPool:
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
            except Exception as exc:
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
            except Exception as exc:
                log.warning("background warm-pool refill failed: %s", exc)

        self._refill_task = asyncio.create_task(_run())
