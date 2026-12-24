from __future__ import annotations

import asyncio
import json
import os
import uuid

from conclave_mcp_kit.stores import connect


def state_url() -> str:
    return os.environ.get("SANDBOX_DB_URL", "postgresql://conclave_sandbox_mcp@localhost:5432/conclave_sandbox")


class SandboxStore:
    """Sandbox records: which sandbox belongs to which task tree and epoch, and every label that went in."""

    def __init__(self, url: str | None = None) -> None:
        self.url = url or state_url()

    async def _one(self, sql: str, params: tuple) -> dict | None:
        async with await connect(self.url) as conn:
            row = await (await conn.execute(sql, params)).fetchone()
            await conn.commit()
            return row

    async def active(self, root_task_id: str, epoch: int) -> dict | None:
        return await self._one(
            "select * from sandbox where root_task_id = %s and epoch = %s and status = 'active'", (root_task_id, epoch)
        )

    async def claim(self, root_task_id: str, space_id: str, epoch: int, template: str, backend: str) -> tuple[dict, bool]:
        """Reserve the task tree's sandbox. Returns (row, created); only the creator starts the backend."""
        row = await self._one(
            """
            insert into sandbox (sandbox_id, root_task_id, space_id, epoch, template, backend)
            values (%s, %s, %s, %s, %s, %s)
            on conflict (root_task_id, epoch) where status = 'active' do nothing
            returning *
            """,
            (f"sbx_{uuid.uuid4().hex[:16]}", root_task_id, space_id, epoch, template, backend),
        )
        if row:
            return row, True
        for _ in range(240):  # another call is starting it; wait for its handle
            existing = await self.active(root_task_id, epoch)
            if existing and existing["handle"]:
                return existing, False
            if existing is None:
                break
            await asyncio.sleep(0.5)
        raise TimeoutError("sandbox is still starting; try again")

    async def set_handle(self, sandbox_id: str, handle: dict) -> None:
        await self._one("update sandbox set handle = %s where sandbox_id = %s returning sandbox_id", (json.dumps(handle), sandbox_id))

    async def add_labels(self, sandbox_id: str, label_ids: list[int]) -> list[int]:
        row = await self._one(
            """
            update sandbox
            set label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l), last_used_at = now()
            where sandbox_id = %s
            returning label_ids
            """,
            (list(label_ids), sandbox_id),
        )
        return list(row["label_ids"]) if row else []

    async def release(self, sandbox_id: str) -> None:
        await self._one(
            "update sandbox set status = 'released', released_at = now() where sandbox_id = %s returning sandbox_id", (sandbox_id,)
        )

    async def event(self, sandbox_id: str, task_id: str, tool: str, detail: dict) -> None:
        await self._one(
            "insert into sandbox_event (sandbox_id, task_id, tool, detail) values (%s, %s, %s, %s) returning event_id",
            (sandbox_id, task_id, tool, json.dumps(detail, default=str)),
        )

    async def idle(self, minutes: int) -> list[dict]:
        async with await connect(self.url) as conn:
            return await (
                await conn.execute(
                    "select * from sandbox where status = 'active' and last_used_at < now() - make_interval(mins => %s)", (minutes,)
                )
            ).fetchall()

    async def all_active(self) -> list[dict]:
        async with await connect(self.url) as conn:
            return await (await conn.execute("select * from sandbox where status = 'active'")).fetchall()

    async def snapshot_sources(self, root_task_id: str, call_digest: str, sources: list[str]) -> list[str]:
        """Atomically freeze cited sources on first call so retries produce identical bytes & SHA-256."""
        async with await connect(self.url) as conn:
            await conn.execute(
                """
                insert into sandbox_source_snapshot (root_task_id, call_digest, sources)
                values (%s, %s, %s)
                on conflict (root_task_id, call_digest) do nothing
                """,
                (root_task_id, call_digest, list(sources)),
            )
            row = await (
                await conn.execute(
                    "select sources from sandbox_source_snapshot where root_task_id = %s and call_digest = %s",
                    (root_task_id, call_digest),
                )
            ).fetchone()
            await conn.commit()
            return list(row["sources"]) if row else list(sources)
