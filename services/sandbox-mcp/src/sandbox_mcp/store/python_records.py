from __future__ import annotations

from sandbox_mcp.store.models import CellRecord
from sandbox_mcp.store.states import OPEN


class PythonRecords:
    async def worker(self, sandbox_id: str) -> dict | None:
        return await self.one("select * from sandbox_worker where sandbox_id = %s", sandbox_id)

    async def set_worker(
        self, sandbox_id: str, generation: int, key: str, *, workspace_mark: str = ""
    ) -> None:
        await self.one(
            """insert into sandbox_worker (sandbox_id, generation, control_key, workspace_mark) values (%s, %s, %s, %s)
               on conflict (sandbox_id) do update
               set generation = excluded.generation, control_key = excluded.control_key,
                   workspace_mark = case when excluded.workspace_mark <> '' then excluded.workspace_mark
                                         else sandbox_worker.workspace_mark end,
                   started_at = now()""",
            sandbox_id,
            generation,
            key,
            workspace_mark,
        )

    async def set_workspace_mark(self, sandbox_id: str, workspace_mark: str) -> None:
        await self.one(
            "update sandbox_worker set workspace_mark = %s where sandbox_id = %s", workspace_mark, sandbox_id
        )

    async def add_cell(
        self, session_id: str, cell_ref: str, task_id: str, code: str, variables: list[str]
    ) -> None:
        async with self.tx() as conn:
            await conn.execute(
                """insert into sandbox_cell (session_id, cell_ref, task_id, code)
                   select session_id, %s, %s, %s from sandbox_session where session_id = %s and state = any(%s)
                   on conflict do nothing""",
                (cell_ref, task_id, code[:8000], session_id, list(OPEN)),
            )
            await conn.execute(
                "update sandbox_session set cells = cells + 1, variables = %s where session_id = %s",
                (variables, session_id),
            )

    async def forget_python(self, session_id: str) -> None:
        """Python started anew: nothing of the earlier steps is in memory any more."""
        async with self.tx() as conn:
            await conn.execute("delete from sandbox_cell where session_id = %s", (session_id,))
            await conn.execute(
                "update sandbox_session set cells = 0, variables = '{}' where session_id = %s", (session_id,)
            )

    async def cells(self, session_id: str, limit: int = 40) -> list[CellRecord]:
        rows = await self.all(
            "select cell_ref, code from sandbox_cell where session_id = %s order by at desc limit %s",
            session_id,
            limit,
        )
        return [CellRecord(cell_ref=str(r["cell_ref"]), code=str(r["code"])) for r in reversed(rows)]

    async def set_jobs(self, session_id: str, has_jobs: bool) -> None:
        await self.one("update sandbox_session set has_jobs = %s where session_id = %s", has_jobs, session_id)
