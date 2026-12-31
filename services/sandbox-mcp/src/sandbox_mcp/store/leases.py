from __future__ import annotations

from sandbox_mcp.store.ids import new_id
from sandbox_mcp.store.states import OPEN, RUNNING


class Leases:
    async def take(
        self, session_id: str, kind: str, task_id: str, tool: str, seconds: float
    ) -> tuple[str, dict | None]:
        """("ok", lease) | ("busy", the lease in the way) | ("moved", None) if the session isn't running (any more)."""
        status, lease, _, _, _ = await self.take_with_context(session_id, kind, task_id, tool, seconds)
        return status, lease

    async def take_with_context(
        self, session_id: str, kind: str, task_id: str, tool: str, seconds: float
    ) -> tuple[str, dict | None, dict | None, dict | None, dict | None]:
        """Acquire a lease and fetch the fresh ``(session, sandbox, worker)`` rows in a single transaction."""
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    "select state, sandbox_id from sandbox_session where session_id = %s for update",
                    (session_id,),
                )
            ).fetchone()
            if not row or row["state"] not in RUNNING:
                return "moved", None, None, None, None
            await conn.execute(
                "delete from sandbox_lease where session_id = %s and expires_at < now()", (session_id,)
            )
            if kind == "run":
                other = await (
                    await conn.execute(
                        """select *, extract(epoch from now() - at)::int as seconds from sandbox_lease
                           where session_id = %s and kind = 'run'""",
                        (session_id,),
                    )
                ).fetchone()
                if other:
                    return "busy", other, None, None, None
            lease = await (
                await conn.execute(
                    """insert into sandbox_lease (lease_id, session_id, kind, task_id, tool, expires_at)
                       values (%s, %s, %s, %s, %s, now() + make_interval(secs => %s)) returning *""",
                    (new_id("lse"), session_id, kind, task_id, tool, seconds),
                )
            ).fetchone()
            fresh_sess = await (
                await conn.execute(
                    "update sandbox_session set state = %s, last_used_at = now() where session_id = %s returning *",
                    ("busy" if kind == "run" else row["state"], session_id),
                )
            ).fetchone()
            sbid = fresh_sess["sandbox_id"] if fresh_sess else row["sandbox_id"]
            sb = None
            worker = None
            if sbid:
                sb = await (
                    await conn.execute(
                        "update sandbox set last_used_at = now() where sandbox_id = %s returning *", (sbid,)
                    )
                ).fetchone()
                worker = await (
                    await conn.execute("select * from sandbox_worker where sandbox_id = %s", (sbid,))
                ).fetchone()
            return "ok", lease, fresh_sess, sb, worker

    async def hold_saved(self, session_id: str, task_id: str, tool: str, seconds: float) -> dict | None:
        """A lease on a session's saved files, whether or not it has a sandbox now or loses it meanwhile: until it is given
        back, none of those files is cleaned up. None if the session is no longer open."""
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    "select 1 as ok from sandbox_session where session_id = %s and state = any(%s) for update",
                    (session_id, list(OPEN)),
                )
            ).fetchone()
            if not row:
                return None
            return await (
                await conn.execute(
                    """insert into sandbox_lease (lease_id, session_id, kind, task_id, tool, expires_at)
                       values (%s, %s, 'saved', %s, %s, now() + make_interval(secs => %s)) returning *""",
                    (new_id("lse"), session_id, task_id, tool, seconds),
                )
            ).fetchone()

    async def drop_lease(self, lease_id: str) -> None:
        """Give back a lease from ``hold_saved``, which never counted as using the session."""
        await self.one("delete from sandbox_lease where lease_id = %s", lease_id)

    async def renew(self, lease_id: str, seconds: float) -> bool:
        """False once the lease is gone: the session was closed under us, or we were too slow."""
        return bool(
            await self.one(
                "update sandbox_lease set expires_at = now() + make_interval(secs => %s) where lease_id = %s returning 1 as ok",
                seconds,
                lease_id,
            )
        )

    async def give_back(self, lease: dict) -> None:
        async with self.tx() as conn:
            gone = await (
                await conn.execute(
                    "delete from sandbox_lease where lease_id = %s returning kind", (lease["lease_id"],)
                )
            ).fetchone()
            await conn.execute(
                """update sandbox_session set last_used_at = now(), state = case when state = 'busy' and %s then 'idle' else state end
                   where session_id = %s and state = any(%s)""",
                (bool(gone and gone["kind"] == "run"), lease["session_id"], list(RUNNING)),
            )
