from __future__ import annotations

import json

from sandbox_mcp.config import Limits
from sandbox_mcp.store.ids import new_id
from sandbox_mcp.store.states import _CAPACITY_LOCK, HOLDS_SANDBOX


class Lifecycle:
    async def begin_start(
        self, session_id: str, holder: str, backend: str, limits: Limits, patience: float
    ) -> tuple[str, dict]:
        """Give the session a sandbox if there is room.

        ("start", sandbox) with the sandbox reserved and the session switching; ("wait", {"for", "place", "own_run"}); or
        ("moved", {}) if someone else is already on it. All servers decide under one lock, so the limits hold.
        Conversations, background runs and subagents each have their own limit, and share the overall one. ``own_run``:
        the run's own subagents fill its limit, so only one of them ending makes room.
        """
        async with self.tx() as conn:
            await conn.execute("select pg_advisory_xact_lock(%s)", (_CAPACITY_LOCK,))
            row = await (
                await conn.execute(
                    "select * from sandbox_session where session_id = %s for update", (session_id,)
                )
            ).fetchone()
            if not row or row["state"] not in ("waiting", "stopped"):
                return "moved", {}
            n = await (
                await conn.execute(
                    """select
                         (select count(*) from sandbox where status in ('starting', 'active', 'stopping') and space_id is not null) as live,
                         (select count(*) from sandbox_session
                            where state = any(%(holds)s) and session_kind = 'run') as background,
                         (select count(*) from sandbox_session
                            where state = any(%(holds)s) and session_kind = 'conversation' and started_by = %(who)s) as mine,
                         (select count(*) from sandbox_session
                            where state = any(%(holds)s) and session_kind = 'sub' and started_by = %(who)s) as my_subs,
                         (select count(*) from sandbox_session
                            where state = any(%(holds)s) and session_kind = 'sub' and root_task_id = %(root)s) as run_subs,
                         (select count(*) from sandbox_session where state = 'waiting' and waiting_for = 'all'
                            and waiting_until > now() and session_id <> %(me)s
                            and waiting_since < coalesce(%(since)s, now())) as ahead""",
                    {
                        "holds": list(HOLDS_SANDBOX),
                        "who": row["started_by"],
                        "root": row["root_task_id"],
                        "me": session_id,
                        "since": row["waiting_since"],
                    },
                )
            ).fetchone()
            own_run = False
            if row["session_kind"] == "run":
                full = "background" if n["background"] >= max(1, limits.max_total // 2) else ""
            elif row["session_kind"] == "sub":
                own_run = n["run_subs"] >= limits.max_sub_per_root
                full = "sub" if own_run or n["my_subs"] >= limits.max_sub_per_person else ""
            else:
                full = "person" if n["mine"] >= limits.max_per_person else ""
            if not full and n["live"] + n["ahead"] >= limits.max_total:
                full = "all"
            if full:
                await conn.execute(
                    """update sandbox_session set state = 'waiting', waiting_for = %s,
                         waiting_since = case when waiting_until > now() then waiting_since else now() end,
                         waiting_until = now() + make_interval(secs => %s)
                       where session_id = %s""",
                    (full, patience, session_id),
                )
                return "wait", {"for": full, "place": n["ahead"] + 1, "own_run": own_run}
            clean = await (
                await conn.execute(
                    """select * from sandbox where status = 'ready' and backend = %s and template = %s
                         and created_at > now() - make_interval(secs => %s)
                       order by created_at limit 1 for update skip locked""",
                    (backend, row["template"], limits.pool_minutes * 60),
                )
            ).fetchone()
            owner = (row["space_id"], row["epoch"], row["root_task_id"], row["label_ids"])
            if clean:
                box = await (
                    await conn.execute(
                        """update sandbox set status = 'active', space_id = %s, epoch = %s, root_task_id = %s, label_ids = %s,
                             last_used_at = now() where sandbox_id = %s returning *""",
                        (*owner, clean["sandbox_id"]),
                    )
                ).fetchone()
            else:
                box = await (
                    await conn.execute(
                        """insert into sandbox (status, space_id, epoch, root_task_id, label_ids, sandbox_id, template, backend)
                           values ('starting', %s, %s, %s, %s, %s, %s, %s) returning *""",
                        (*owner, new_id("sbx"), row["template"], backend),
                    )
                ).fetchone()
            await conn.execute(
                """update sandbox_session set state = 'starting', sandbox_id = %s, switch_by = %s,
                     switch_until = now() + make_interval(secs => %s), waiting_for = null, waiting_since = null, waiting_until = null
                   where session_id = %s""",
                (box["sandbox_id"], holder, limits.switch_seconds, session_id),
            )
            return "start", box

    async def created(self, sandbox_id: str, handle: dict, *, ready: bool = False) -> bool:
        """The container exists. False if it was given up in the meantime, in which case it must be destroyed."""
        return bool(
            await self.one(
                "update sandbox set handle = %s, status = %s where sandbox_id = %s and status = 'starting' returning 1 as ok",
                json.dumps(handle),
                "ready" if ready else "active",
                sandbox_id,
            )
        )

    async def started(self, session_id: str, holder: str) -> bool:
        return bool(
            await self.one(
                """update sandbox_session set state = 'ready', switch_by = null, switch_until = null, last_used_at = now(),
                     stopped_at = null, cells = 0, variables = '{}', has_jobs = false, save_failures = 0
                   where session_id = %s and state = 'starting' and switch_by = %s returning 1 as ok""",
                session_id,
                holder,
            )
        )

    async def extend_switch(self, session_id: str, holder: str, seconds: float) -> bool:
        """Advance ``switch_until`` while a starting/saving transfer is actively moving bytes."""
        return bool(
            await self.one(
                """update sandbox_session
                   set switch_until = now() + make_interval(secs => %s)
                   where session_id = %s and state in ('starting', 'saving') and switch_by = %s
                   returning 1 as ok""",
                seconds,
                session_id,
                holder,
            )
        )

    async def pick_idle(
        self,
        person: str,
        full: str,
        holder: str,
        limits: Limits,
        *,
        exclude_root_task_id: str | None = None,
        exclude_scope_key: str | None = None,
    ) -> dict | None:
        """The idle session that can best do without its sandbox, now switching to "saving".

        ``full`` is the limit that was reached (see ``begin_start``). Only a session that counts towards that limit is
        put away: ending any other costs somebody their variables and frees no place.
        Sessions with unsaved or failed-save files are kept alive rather than evicted for capacity.

        A subagent never puts away its lead or the lead's other subagents. ``exclude_root_task_id`` is their run. The
        lead's own session may have been opened by an earlier question, so ``exclude_scope_key`` names it as well.
        """
        return await self.one(
            """update sandbox_session set state = 'saving', switch_by = %s, switch_until = now() + make_interval(secs => %s)
               where session_id = (
                 select s.session_id from sandbox_session s
                 where s.state in ('ready', 'idle') and not s.has_jobs
                   and s.save_state not in ('failed', 'partial')
                   and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now())
                   and case %s when 'person' then s.started_by = %s and s.session_kind = 'conversation'
                               when 'background' then s.session_kind = 'run'
                               when 'sub' then s.started_by = %s and s.session_kind = 'sub'
                               else true end
                   and s.root_task_id is distinct from %s and s.scope_key is distinct from %s
                   and s.last_used_at < now() - make_interval(secs => case when s.started_by = %s then %s else %s end)
                 order by s.last_used_at limit 1 for update skip locked)
               returning *""",
            holder,
            limits.switch_seconds,
            full,
            person,
            person,
            exclude_root_task_id,
            exclude_scope_key,
            person,
            limits.yield_own_minutes * 60,
            limits.yield_other_minutes * 60,
        )

    async def begin_stop(self, session_id: str, holder: str, seconds: float) -> dict | None:
        """Start putting a session away, unless someone is using it."""
        return await self.one(
            """update sandbox_session s set state = 'saving', switch_by = %s, switch_until = now() + make_interval(secs => %s)
               where session_id = %s and state in ('ready', 'busy', 'idle')
                 and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now())
               returning *""",
            holder,
            seconds,
            session_id,
        )

    async def pending_snapshot(self, session_id: str, holder: str, uri: str) -> bool:
        return bool(
            await self.one(
                """update sandbox_session set snapshot_pending = %s
                   where session_id = %s and state = 'saving' and switch_by = %s returning 1 as ok""",
                uri,
                session_id,
                holder,
            )
        )

    async def stopped(self, session_id: str, holder: str, snapshot: dict | None, notice: str) -> str | None:
        """The files are safe: let go of the sandbox.

        When ``snapshot`` is ``None`` (the incremental-save fast path), the session's already-committed
        ``snapshot_uri`` / ``snapshot_sha`` / ``snapshot_manifest`` are preserved untouched.
        Returns an older snapshot URI to delete (if replaced), ``""`` if none, or ``None`` if the session
        was closed or taken over in the meantime.
        """
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    "select * from sandbox_session where session_id = %s and state = 'saving' and switch_by = %s for update",
                    (session_id, holder),
                )
            ).fetchone()
            if not row:
                return None
            await self._let_go(conn, row)
            if snapshot is None:
                await conn.execute(
                    """update sandbox_session set state = 'stopped', stopped_at = now(), switch_by = null, switch_until = null,
                         cells = 0, variables = '{}', has_jobs = false, save_failures = 0, snapshot_pending = null,
                         notice = %s, notice_seq = notice_seq + 1
                       where session_id = %s""",
                    (notice, session_id),
                )
                return ""
            await conn.execute(
                """update sandbox_session set state = 'stopped', stopped_at = now(), switch_by = null, switch_until = null,
                     cells = 0, variables = '{}', has_jobs = false, save_failures = 0, snapshot_pending = null,
                     notice = %s, notice_seq = notice_seq + 1,
                     snapshot_uri = %s, snapshot_sha = %s, snapshot_bytes = %s, snapshot_files = %s, snapshot_left_out = %s,
                     snapshot_at = case when %s::text is null then null else now() end
                   where session_id = %s""",
                (
                    notice,
                    snapshot.get("uri"),
                    snapshot.get("sha"),
                    snapshot.get("bytes"),
                    snapshot.get("files"),
                    snapshot.get("left_out", []),
                    snapshot.get("uri"),
                    session_id,
                ),
            )
            old = row["snapshot_uri"] or ""
            return old if old != snapshot.get("uri") else ""
