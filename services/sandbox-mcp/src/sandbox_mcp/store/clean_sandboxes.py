from __future__ import annotations

from sandbox_mcp.config import Limits
from sandbox_mcp.store.models import LiveWorker, WarmWorker


class CleanSandboxes:
    async def to_destroy(self, limits: Limits) -> list[dict]:
        """Sandboxes nobody may use again, that nobody owns, or that waited in the pool for too long."""
        return await self.all(
            """select b.* from sandbox b where
                 status in ('stopping', 'failed')
                 or (status = 'starting' and created_at < now() - make_interval(secs => %s))
                 or (status = 'ready' and created_at < now() - make_interval(secs => %s))
                 or (status = 'active' and last_used_at < now() - make_interval(secs => %s)
                     and not exists (select 1 from sandbox_session s where s.sandbox_id = b.sandbox_id))
               order by created_at limit 100""",
            limits.switch_seconds * 2,
            limits.pool_minutes * 60,
            max(limits.idle_minutes, 5) * 60,
        )

    async def without_session(self) -> list[dict]:
        """Sandboxes of the previous version, or whose session is gone."""
        return await self.all(
            """select b.* from sandbox b where status = 'active'
                 and not exists (select 1 from sandbox_session s where s.sandbox_id = b.sandbox_id) limit 200"""
        )

    async def surplus_clean(self, limits: Limits) -> list[dict]:
        """Clean sandboxes beyond the pool's size, or in the way of the overall limit."""
        return await self.all(
            """select b.* from (
                 select *, row_number() over (order by created_at desc) as n,
                        (select count(*) from sandbox where status in ('starting', 'active', 'stopping') and space_id is not null) as live
                 from sandbox where status = 'ready') b
               where n > least(%s, greatest(0, %s - live))""",
            limits.pool_size,
            limits.max_total,
        )

    async def live_sandbox_ids(self) -> set[str]:
        """Every sandbox_id Postgres still considers present on the backend."""
        rows = await self.all(
            "select sandbox_id from sandbox where status in ('starting', 'ready', 'active', 'stopping')"
        )
        return {str(r["sandbox_id"]) for r in rows}

    async def all_live_workers(self) -> list[LiveWorker]:
        """Every live sandbox (warm pool, idle, busy/leased, background jobs, restoring, saving) with a supervisor."""
        rows = await self.all(
            """select b.sandbox_id, b.status, b.handle, b.unreachable_since, coalesce(w.workspace_mark, '') as workspace_mark,
                      w.generation, w.control_key,
                      s.session_id, s.snapshot_uri, s.snapshot_sha, coalesce(s.snapshot_files, 0) as snapshot_files
               from sandbox b
               join sandbox_worker w on w.sandbox_id = b.sandbox_id
               left join sandbox_session s on s.sandbox_id = b.sandbox_id
               where b.status in ('starting', 'ready', 'active') and b.handle <> '{}'
               order by b.created_at"""
        )
        return [
            LiveWorker(
                sandbox_id=str(r["sandbox_id"]),
                status=str(r["status"]),
                handle=dict(r["handle"]),
                workspace_mark=str(r["workspace_mark"] or ""),
                generation=int(r["generation"]),
                control_key=str(r["control_key"]),
                session_id=str(r["session_id"]) if r["session_id"] is not None else None,
                snapshot_uri=str(r["snapshot_uri"]) if r["snapshot_uri"] is not None else None,
                snapshot_sha=str(r["snapshot_sha"]) if r["snapshot_sha"] is not None else None,
                snapshot_files=int(r["snapshot_files"] or 0),
                unreachable_since=r.get("unreachable_since"),
            )
            for r in rows
        ]

    async def warm_workers(self) -> list[WarmWorker]:
        """Ready warm-pool sandboxes with a running supervisor to heartbeat while the server is alive."""
        rows = await self.all(
            """select b.sandbox_id, b.handle, w.generation, w.control_key
               from sandbox b join sandbox_worker w using (sandbox_id)
               where b.status = 'ready' and b.handle <> '{}'"""
        )
        return [
            WarmWorker(
                sandbox_id=str(r["sandbox_id"]),
                handle=dict(r["handle"]),
                generation=int(r["generation"]),
                control_key=str(r["control_key"]),
            )
            for r in rows
        ]

    async def snapshot_sources(self, root_task_id: str, call_digest: str, sources: list[str]) -> list[str]:
        """Atomically freeze cited sources on first call so retries produce identical bytes & SHA-256."""
        async with self.tx() as conn:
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
            return list(row["sources"]) if row else list(sources)
