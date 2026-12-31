from __future__ import annotations

import json
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from datetime import datetime

import psycopg
from conclave_mcp_kit.stores import connect

from sandbox_mcp.config import Limits
from sandbox_mcp.store.ids import new_id
from sandbox_mcp.store.states import _CAPACITY_LOCK, _FOR_CORE, _UPKEEP_LOCK, HOLDS_SANDBOX, OPEN


class UpkeepRecords:
    async def running_unleased(self) -> list[dict]:
        """Running sessions with no active lease, for upkeep liveness & background-job checks."""
        return await self.all(
            """select s.*, b.handle, coalesce(w.workspace_mark, '') as workspace_mark
               from sandbox_session s
               join sandbox b using (sandbox_id)
               left join sandbox_worker w on w.sandbox_id = s.sandbox_id
               where s.state in ('ready', 'idle')
                 and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now())
               order by s.last_used_at limit 200"""
        )

    async def lose_sandbox(self, session_id: str, notice: str, *, sandbox_id: str | None = None) -> bool:
        """The sandbox died or never came up. The session goes back to its last saved files, if it has any."""
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    """select * from sandbox_session where session_id = %s and state = any(%s)
                         and (%s::text is null or sandbox_id = %s) for update""",
                    (session_id, list(HOLDS_SANDBOX), sandbox_id, sandbox_id),
                )
            ).fetchone()
            if not row:
                return False
            await self._let_go(conn, row)
            await conn.execute(
                """update sandbox_session set state = 'stopped', stopped_at = now(), switch_by = null, switch_until = null,
                     cells = 0, variables = '{}', has_jobs = false, last_used_at = now(), snapshot_pending = null,
                     notice = case when %s = '' then notice else %s end, notice_seq = notice_seq + (%s <> '')::int
                   where session_id = %s""",
                (notice, notice, notice, session_id),
            )
            return True

    @staticmethod
    async def _let_go(conn: psycopg.AsyncConnection, row: dict) -> None:
        """Take the sandbox away from its session for good. It is destroyed next, by us or by the clean-up.

        Whoever was using the sandbox no longer is. Whoever is copying the saved files still is."""
        await conn.execute(
            "delete from sandbox_lease where session_id = %s and kind <> 'saved'", (row["session_id"],)
        )
        await conn.execute("delete from sandbox_cell where session_id = %s", (row["session_id"],))
        await conn.execute(
            "update sandbox_session set sandbox_id = null where session_id = %s", (row["session_id"],)
        )
        await conn.execute(
            "update sandbox set status = 'stopping' where sandbox_id = %s and status in ('starting', 'active')",
            (row["sandbox_id"],),
        )

    async def begin_close(self, session_id: str, reason: str) -> dict | None:
        """From here on nothing can use the session or find it. Returns the row as it was."""
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    "select * from sandbox_session where session_id = %s and state = any(%s) for update",
                    (session_id, list(OPEN)),
                )
            ).fetchone()
            if not row:
                return None
            await self._let_go(conn, row)
            await conn.execute("delete from sandbox_lease where session_id = %s", (session_id,))
            await conn.execute("delete from sandbox_input where session_id = %s", (session_id,))
            await conn.execute("delete from sandbox_session_task where session_id = %s", (session_id,))
            await conn.execute(
                """update sandbox_session set state = 'closing', close_reason = %s, variables = '{}', cells = 0,
                     switch_by = null, switch_until = null, waiting_until = null where session_id = %s""",
                (reason, session_id),
            )
            return row

    async def closed(self, session_id: str) -> bool:
        """Mark a closing session ``closed`` ONLY once every tracked storage object record is gone."""
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    """update sandbox_session s set
                         state = 'closed', closed_at = now(), snapshot_uri = null, snapshot_pending = null,
                         snapshot_sha = null, snapshot_left_out = '{}', snapshot_manifest = '{}'::jsonb,
                         save_state = 'none', save_error = '', unsaved_files = '{}'
                       where s.session_id = %s and s.state = 'closing'
                         and s.snapshot_uri is null and s.snapshot_pending is null
                         and not exists (select 1 from sandbox_object o where o.session_id = s.session_id)
                       returning 1 as ok""",
                    (session_id,),
                )
            ).fetchone()
            return bool(row)

    async def reserve_clean(self, backend: str, template: str, limits: Limits) -> dict | None:
        """A place in the pool, if it isn't full and there is room for it."""
        async with self.tx() as conn:
            await conn.execute("select pg_advisory_xact_lock(%s)", (_CAPACITY_LOCK,))
            n = await (
                await conn.execute(
                    """select count(*) filter (where space_id is null) as clean, count(*) as total
                       from sandbox where status in ('starting', 'ready', 'active', 'stopping')"""
                )
            ).fetchone()
            if n["clean"] >= limits.pool_size or n["total"] >= limits.max_total:
                return None
            return await (
                await conn.execute(
                    "insert into sandbox (status, sandbox_id, template, backend) values ('starting', %s, %s, %s) returning *",
                    (new_id("sbx"), template, backend),
                )
            ).fetchone()

    async def stopping(self, sandbox_id: str) -> bool:
        """Atomically transition an unowned sandbox to ``stopping`` under ``_CAPACITY_LOCK``.

        Returns ``False`` if an active session owns the sandbox (e.g. ``begin_start`` claimed a warm sandbox
        before upkeep destroyed it), so the caller must NOT destroy it.
        """
        async with self.tx() as conn:
            await conn.execute("select pg_advisory_xact_lock(%s)", (_CAPACITY_LOCK,))
            row = await (
                await conn.execute(
                    """update sandbox b set status = 'stopping'
                       where b.sandbox_id = %s
                         and b.status in ('starting', 'ready', 'active', 'stopping', 'failed')
                         and not exists (select 1 from sandbox_session s where s.sandbox_id = b.sandbox_id)
                       returning 1 as ok""",
                    (sandbox_id,),
                )
            ).fetchone()
            return bool(row)

    async def released(self, sandbox_id: str) -> None:
        """Destroyed: the folder or container and everything in it are gone."""
        async with self.tx() as conn:
            await conn.execute("delete from sandbox_worker where sandbox_id = %s", (sandbox_id,))
            await conn.execute(
                "update sandbox set status = 'released', released_at = now() where sandbox_id = %s and status <> 'released'",
                (sandbox_id,),
            )

    async def event(
        self,
        sandbox_id: str | None,
        session_id: str,
        task_id: str,
        tool: str,
        detail: dict,
        *,
        root_task_id: str | None = None,
        session_kind: str | None = None,
        parent_session_id: str | None = None,
        report_to_core: bool = False,
    ) -> tuple[int, datetime]:
        """Also for a session that has no sandbox. Without ``root_task_id``, the run is the one that opened the session.
        With ``report_to_core`` it waits in ``unreported`` until ``reported``. Returns its number and when it happened."""
        row = await self.one(
            """insert into sandbox_event (sandbox_id, session_id, task_id, tool, detail, root_task_id, session_kind,
                                          parent_session_id, report_to_core)
               values (%s, %s, %s, %s, %s,
                       coalesce(%s, (select root_task_id from sandbox_session where session_id = %s)), %s, %s, %s)
               returning event_id, at""",
            sandbox_id,
            session_id,
            task_id,
            tool,
            json.dumps(detail, default=str),
            root_task_id,
            session_id,
            session_kind,
            parent_session_id,
            report_to_core,
        )
        return int(row["event_id"]), row["at"]

    async def note_use(
        self, session_id: str, sandbox_id: str, task_id: str, root_task_id: str
    ) -> dict | None:
        """From now on this task is the last one that worked in the session.

        The first time a task works in a session it didn't open, that is an event for core (``session.used``), which is
        returned as in ``unreported``. The update holds the row, so two calls of one task at once still make one event."""
        async with self.tx() as conn:
            await conn.execute(
                "update sandbox_session set last_task_id = %s, last_root_task_id = %s where session_id = %s",
                (task_id, root_task_id, session_id),
            )
            return await (
                await conn.execute(
                    f"""insert into sandbox_event (sandbox_id, session_id, task_id, tool, root_task_id, session_kind,
                                                  parent_session_id, report_to_core)
                       select %s, session_id, %s, 'session.used', %s, session_kind, parent_session_id, true
                       from sandbox_session where session_id = %s and not exists (
                         select 1 from sandbox_event where root_task_id = %s and task_id = %s and session_id = %s
                           and tool in ('session.opened', 'session.used'))
                       returning {_FOR_CORE}""",
                    (sandbox_id, task_id, root_task_id, session_id, root_task_id, task_id, session_id),
                )
            ).fetchone()

    async def unreported(self, after: int = 0, limit: int = 200) -> list[dict]:
        """Events core doesn't have yet, as far as we know, oldest first."""
        return await self.all(
            f"""select {_FOR_CORE} from sandbox_event where report_to_core and reported_at is null and event_id > %s
                order by event_id limit %s""",
            after,
            limit,
        )

    async def reported(self, event_id: int, error: str | None = None) -> None:
        """Core has the event, or will never take it because of ``error``. Either way it isn't sent again."""
        await self.one(
            "update sandbox_event set reported_at = now(), report_error = %s where event_id = %s and reported_at is null",
            error,
            event_id,
        )

    async def last_session_of(self, sandbox_id: str) -> dict | None:
        """The session a sandbox belonged to, also after it let go of it. None for one that was never used."""
        return await self.one(
            """select s.* from sandbox_event e join sandbox_session s using (session_id)
               where e.sandbox_id = %s order by e.event_id desc limit 1""",
            sandbox_id,
        )

    @asynccontextmanager
    async def only_one(self) -> AsyncIterator[bool]:
        """One server at a time does the clean-up. If it dies, its connection does too and the next one takes over."""
        conn = await connect(self.url)
        try:
            await conn.set_autocommit(True)
            row = await (
                await conn.execute("select pg_try_advisory_lock(%s) as mine", (_UPKEEP_LOCK,))
            ).fetchone()
            yield bool(row and row["mine"])
        finally:
            await conn.close()

    async def drop_dead_leases(self) -> None:
        async with self.tx() as conn:
            await conn.execute("delete from sandbox_lease where expires_at < now()")
            await conn.execute(
                """update sandbox_session s set state = 'idle' where state = 'busy'
                     and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.kind = 'run')"""
            )

    async def open_sessions(self) -> list[dict]:
        """What core needs to say whether a session's room is still there. Not the file lists, which can be long."""
        return await self.all(
            """select session_id, space_id, epoch, thread_root_id, root_task_id, background, session_kind, owner_task_id,
                      reset_marker, state
               from sandbox_session where state = any(%s) order by session_id""",
            list(OPEN),
        )

    async def open_subs(self, person: str, root_task_id: str) -> list[dict]:
        """The subagent sessions that may stand in the way of another one of this person or run."""
        return await self.all(
            """select session_id, space_id, epoch, thread_root_id, root_task_id, background, session_kind, owner_task_id
               from sandbox_session where session_kind = 'sub' and state = any(%s) and state <> 'stopped'
                 and (started_by = %s or root_task_id = %s) order by session_id limit 200""",
            list(OPEN),
            person,
            root_task_id,
        )

    async def unused(self, limits: Limits) -> list[dict]:
        """Running sessions that have been idle for too long, or whose sandbox is too old, and that nobody is using."""
        return await self.all(
            """select s.*, b.created_at < now() - make_interval(secs => %s) as too_old,
                      s.last_used_at < now() - make_interval(secs => %s) as job_over
               from sandbox_session s join sandbox b using (sandbox_id)
               where s.state in ('ready', 'idle')
                 and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now())
                 and (s.last_used_at < now() - make_interval(secs => case s.session_kind when 'run' then %s when 'sub' then %s else %s end)
                      or b.created_at < now() - make_interval(secs => %s))
               order by s.last_used_at limit 50""",
            limits.max_age_hours * 3600,
            limits.job_minutes * 60,
            limits.background_idle_minutes * 60,
            limits.sub_idle_minutes * 60,
            limits.idle_minutes * 60,
            limits.max_age_hours * 3600,
        )

    async def expired(self, limits: Limits) -> list[dict]:
        return await self.all(
            """select * from sandbox_session where state in ('stopped', 'waiting')
                 and last_used_at < now() - make_interval(secs => %s) and coalesce(waiting_until, now()) <= now() limit 200""",
            limits.retention_days * 86400,
        )

    async def stuck_switches(self) -> list[dict]:
        return await self.all(
            "select * from sandbox_session where state in ('starting', 'saving') and switch_until < now()"
        )

    async def half_closed(self) -> list[dict]:
        """Sessions still awaiting storage deletion, prioritizing revoked/access-changed data first."""
        return await self.all(
            """select * from sandbox_session where state = 'closing'
               order by
                 case close_reason
                   when 'revoked' then 0
                   when 'access_changed' then 1
                   when 'ended' then 2
                   when 'reset' then 3
                   else 4
                 end,
                 last_used_at asc,
                 session_id asc
               limit 200"""
        )
