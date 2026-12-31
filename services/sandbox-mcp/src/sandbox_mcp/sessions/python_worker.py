from __future__ import annotations

import asyncio
import secrets
from collections.abc import Awaitable, Callable

from sandbox_mcp.sessions.settings import T


class PythonWorker:
    async def _start_worker(self, sandbox_id: str, handle: dict, gen: int, *, ws_mark: str = "") -> dict:
        key = secrets.token_hex(32)
        await self.store.set_worker(sandbox_id, gen, key, workspace_mark=ws_mark)
        await self.worker.start(
            handle, key, gen, max_quiet=self.limits.supervisor_quiet_seconds, ws_mark=ws_mark
        )
        return {"sandbox_id": sandbox_id, "generation": gen, "control_key": key, "workspace_mark": ws_mark}

    async def _restart_worker(
        self, session_id: str, sandbox_id: str, handle: dict, *, ws_mark: str = ""
    ) -> dict:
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

    async def _retry(self, fn: Callable[[], Awaitable[T]]) -> T:
        attempts = max(1, int(self.limits.save_retries))
        last_exc: Exception | None = None
        for attempt in range(attempts):
            try:
                return await fn()
            except Exception as exc:
                last_exc = exc
                if attempt + 1 < attempts:
                    await asyncio.sleep(0.1 * (2**attempt))
        assert last_exc is not None
        raise last_exc
