"""The records behind sessions and sandboxes. Every step that two servers could race for is one short transaction here."""

from __future__ import annotations

import asyncio
import json
import os
import uuid
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from contextvars import ContextVar

import psycopg
from conclave_mcp_kit.stores import connect

from .config import Limits

OPEN = ("waiting", "starting", "ready", "busy", "idle", "saving", "stopped")
RUNNING = ("ready", "busy", "idle")
HOLDS_SANDBOX = ("starting", "ready", "busy", "idle", "saving")
_CAPACITY_LOCK = 0x5A4D_0001
_UPKEEP_LOCK = 0x5A4D_0002


def state_url() -> str:
    return os.environ.get("SANDBOX_DB_URL", "postgresql://conclave_sandbox_mcp@localhost:5432/conclave_sandbox")


def new_id(prefix: str) -> str:
    return f"{prefix}_{uuid.uuid4().hex[:16]}"


class _Shared:
    """One connection for one tool call, opened on first use. Its short transactions take turns."""

    def __init__(self, url: str) -> None:
        self.url, self.lock, self.conn = url, asyncio.Lock(), None

    async def get(self) -> psycopg.AsyncConnection:
        if self.conn is None or self.conn.closed:
            self.conn = await connect(self.url)
        return self.conn

    async def close(self) -> None:
        if self.conn is not None:
            await self.conn.close()


_SHARED: ContextVar[_Shared | None] = ContextVar("sandbox_store_connection", default=None)


class SandboxStore:
    def __init__(self, url: str | None = None) -> None:
        self.url = url or state_url()

    @asynccontextmanager
    async def one_connection(self) -> AsyncIterator[None]:
        """Within this block every statement uses the same connection, which is closed at the end."""
        shared = _Shared(self.url)
        token = _SHARED.set(shared)
        try:
            yield
        finally:
            _SHARED.reset(token)
            await shared.close()

    @asynccontextmanager
    async def tx(self) -> AsyncIterator[psycopg.AsyncConnection]:
        shared = _SHARED.get()
        if shared is None or shared.url != self.url:
            conn = await connect(self.url)
            try:
                async with conn.transaction():
                    yield conn
            finally:
                await conn.close()
            return
        async with shared.lock:
            conn = await shared.get()
            async with conn.transaction():
                yield conn

    async def one(self, sql: str, *params: object) -> dict | None:
        async with self.tx() as conn:
            cur = await conn.execute(sql, params)
            return await cur.fetchone() if cur.description else None

    async def all(self, sql: str, *params: object) -> list[dict]:
        async with self.tx() as conn:
            return await (await conn.execute(sql, params)).fetchall()

    # Sessions

    async def open_session(self, scope: dict, template: str = "python") -> dict:
        """The scope's session, made now if there is none."""
        async with self.tx() as conn:
            for _ in range(5):
                row = await (
                    await conn.execute(
                        "select * from sandbox_session where scope_key = %s and state = any(%s)", (scope["key"], list(OPEN))
                    )
                ).fetchone()
                if row:
                    return row
                # A sandbox from before sessions existed carries on as this conversation's first one.
                old = await (
                    await conn.execute(
                        """select * from sandbox b where root_task_id = %s and epoch = %s and space_id = %s and status = 'active'
                             and handle <> '{}' and not exists (select 1 from sandbox_session s where s.sandbox_id = b.sandbox_id)
                           for update skip locked""",
                        (scope["root_task_id"], scope["epoch"], scope["space_id"]),
                    )
                ).fetchone()
                row = await (
                    await conn.execute(
                        """insert into sandbox_session (session_id, scope_key, space_id, epoch, thread_root_id, root_task_id,
                             started_by, background, template, state, sandbox_id, label_ids, reset_marker)
                           values (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                           on conflict (scope_key) where state not in ('closing', 'closed', 'failed') do nothing
                           returning *""",
                        (
                            new_id("ses"), scope["key"], scope["space_id"], scope["epoch"], scope["thread_root_id"],
                            scope["root_task_id"], scope["requested_by"], scope["background"], template,
                            "idle" if old else "waiting", old["sandbox_id"] if old else None,
                            old["label_ids"] if old else [], scope["reset_marker"],
                        ),
                    )
                ).fetchone()  # fmt: skip
                if row:
                    return row
        raise RuntimeError("could not open a session")

    async def session(self, session_id: str) -> dict | None:
        return await self.one("select * from sandbox_session where session_id = %s", session_id)

    async def find(self, scope_key: str) -> dict | None:
        return await self.one(
            "select * from sandbox_session where scope_key = %s and state = any(%s)", scope_key, list(OPEN)
        )

    async def sandbox(self, sandbox_id: str | None) -> dict | None:
        return await self.one("select * from sandbox where sandbox_id = %s", sandbox_id) if sandbox_id else None

    # Leases: who is using a session right now

    async def take(self, session_id: str, kind: str, task_id: str, tool: str, seconds: float) -> tuple[str, dict | None]:
        """("ok", lease) | ("busy", the lease in the way) | ("moved", None) if the session isn't running (any more)."""
        async with self.tx() as conn:
            row = await (
                await conn.execute("select state from sandbox_session where session_id = %s for update", (session_id,))
            ).fetchone()
            if not row or row["state"] not in RUNNING:
                return "moved", None
            await conn.execute("delete from sandbox_lease where session_id = %s and expires_at < now()", (session_id,))
            if kind == "run":
                other = await (
                    await conn.execute(
                        """select *, extract(epoch from now() - at)::int as seconds from sandbox_lease
                           where session_id = %s and kind = 'run'""",
                        (session_id,),
                    )
                ).fetchone()
                if other:
                    return "busy", other
            lease = await (
                await conn.execute(
                    """insert into sandbox_lease (lease_id, session_id, kind, task_id, tool, expires_at)
                       values (%s, %s, %s, %s, %s, now() + make_interval(secs => %s)) returning *""",
                    (new_id("lse"), session_id, kind, task_id, tool, seconds),
                )
            ).fetchone()
            await conn.execute(
                "update sandbox_session set state = %s, last_used_at = now() where session_id = %s",
                ("busy" if kind == "run" else row["state"], session_id),
            )
            await conn.execute(
                """update sandbox set last_used_at = now()
                   where sandbox_id = (select sandbox_id from sandbox_session where session_id = %s)""",
                (session_id,),
            )
            return "ok", lease

    async def renew(self, lease_id: str, seconds: float) -> bool:
        """False once the lease is gone: the session was closed under us, or we were too slow."""
        return bool(
            await self.one(
                "update sandbox_lease set expires_at = now() + make_interval(secs => %s) where lease_id = %s returning 1 as ok",
                seconds, lease_id,
            )
        )  # fmt: skip

    async def give_back(self, lease: dict) -> None:
        async with self.tx() as conn:
            gone = await (
                await conn.execute("delete from sandbox_lease where lease_id = %s returning kind", (lease["lease_id"],))
            ).fetchone()
            await conn.execute(
                """update sandbox_session set last_used_at = now(), state = case when state = 'busy' and %s then 'idle' else state end
                   where session_id = %s and state = any(%s)""",
                (bool(gone and gone["kind"] == "run"), lease["session_id"], list(RUNNING)),
            )

    # Labels and what each question has on record

    async def add_labels(self, session_id: str, label_ids: list[int]) -> list[int]:
        """Before anything goes in. Returns everything that ever entered, or nothing if the session is no longer open."""
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    """update sandbox_session
                       set label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l)
                       where session_id = %s and state = any(%s) returning label_ids, sandbox_id""",
                    (list(label_ids), session_id, list(OPEN)),
                )
            ).fetchone()
            if not row:
                raise LookupError(session_id)
            await conn.execute(
                """update sandbox set label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l)
                   where sandbox_id = %s""",
                (row["label_ids"], row["sandbox_id"]),
            )
            return list(row["label_ids"])

    async def add_input(self, session_id: str, artifact_id: str, name: str, path: str, label_ids: list[int]) -> None:
        await self.one(
            """insert into sandbox_input (session_id, artifact_id, name, path, label_ids) values (%s, %s, %s, %s, %s)
               on conflict (session_id, artifact_id) do update set path = excluded.path""",
            session_id, artifact_id, name[:300], path[:500], sorted(set(label_ids)),
        )  # fmt: skip

    async def unrecorded(self, session_id: str, root_task_id: str) -> tuple[list[int], list[dict], int]:
        """What entered the session that core has no record of for this task tree: labels, inputs, and the last notice seen."""
        async with self.tx() as conn:
            seen = await (
                await conn.execute(
                    """insert into sandbox_session_task (session_id, root_task_id)
                       select session_id, %s from sandbox_session where session_id = %s
                       on conflict (session_id, root_task_id) do update set root_task_id = excluded.root_task_id
                       returning *""",
                    (root_task_id, session_id),
                )
            ).fetchone()
            if not seen:
                raise LookupError(session_id)
            labels = await (
                await conn.execute(
                    """select l from sandbox_session, unnest(label_ids) as l
                       where session_id = %s and l <> all(%s) order by l""",
                    (session_id, seen["label_ids"]),
                )
            ).fetchall()
            inputs = await (
                await conn.execute(
                    "select * from sandbox_input where session_id = %s and artifact_id <> all(%s) order by at",
                    (session_id, seen["inputs"]),
                )
            ).fetchall()
            return [r["l"] for r in labels], inputs, seen["notice_seen"]

    async def recorded(self, session_id: str, root_task_id: str, labels: list[int], inputs: list[str]) -> None:
        await self.one(
            """update sandbox_session_task set
                 label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l),
                 inputs = array(select distinct i from unnest(inputs || %s::text[]) as i)
               where session_id = %s and root_task_id = %s""",
            labels, inputs, session_id, root_task_id,
        )  # fmt: skip

    async def notice_seen(self, session_id: str, root_task_id: str, seq: int) -> None:
        await self.one(
            "update sandbox_session_task set notice_seen = greatest(notice_seen, %s) where session_id = %s and root_task_id = %s",
            seq, session_id, root_task_id,
        )  # fmt: skip

    async def set_notice(self, session_id: str, text: str) -> None:
        """Something was lost: every question that uses the session from now on is told, once."""
        await self.one(
            "update sandbox_session set notice = %s, notice_seq = notice_seq + 1 where session_id = %s", text, session_id
        )

    # Python in a session

    async def worker(self, sandbox_id: str) -> dict | None:
        return await self.one("select * from sandbox_worker where sandbox_id = %s", sandbox_id)

    async def set_worker(self, sandbox_id: str, generation: int, key: str) -> None:
        await self.one(
            """insert into sandbox_worker (sandbox_id, generation, control_key) values (%s, %s, %s)
               on conflict (sandbox_id) do update
               set generation = excluded.generation, control_key = excluded.control_key, started_at = now()""",
            sandbox_id, generation, key,
        )  # fmt: skip

    async def add_cell(self, session_id: str, cell_ref: str, task_id: str, code: str, variables: list[str]) -> None:
        async with self.tx() as conn:
            await conn.execute(
                """insert into sandbox_cell (session_id, cell_ref, task_id, code)
                   select session_id, %s, %s, %s from sandbox_session where session_id = %s and state = any(%s)
                   on conflict do nothing""",
                (cell_ref, task_id, code[:8000], session_id, list(OPEN)),
            )
            await conn.execute(
                "update sandbox_session set cells = cells + 1, variables = %s where session_id = %s", (variables, session_id)
            )

    async def forget_python(self, session_id: str) -> None:
        """Python started anew: nothing of the earlier steps is in memory any more."""
        async with self.tx() as conn:
            await conn.execute("delete from sandbox_cell where session_id = %s", (session_id,))
            await conn.execute(
                "update sandbox_session set cells = 0, variables = '{}' where session_id = %s", (session_id,)
            )

    async def cells(self, session_id: str, limit: int = 40) -> list[dict]:
        rows = await self.all(
            "select cell_ref, code from sandbox_cell where session_id = %s order by at desc limit %s", session_id, limit
        )
        return rows[::-1]

    async def set_jobs(self, session_id: str, has_jobs: bool) -> None:
        await self.one("update sandbox_session set has_jobs = %s where session_id = %s", has_jobs, session_id)

    # Getting a sandbox

    async def begin_start(self, session_id: str, holder: str, backend: str, limits: Limits, patience: float) -> tuple[str, dict]:
        """Give the session a sandbox if there is room.

        ("start", sandbox) with the sandbox reserved and the session switching; ("wait", {"for", "place"}); or
        ("moved", {}) if someone else is already on it. All servers decide under one lock, so the limits hold.
        """
        async with self.tx() as conn:
            await conn.execute("select pg_advisory_xact_lock(%s)", (_CAPACITY_LOCK,))
            row = await (
                await conn.execute("select * from sandbox_session where session_id = %s for update", (session_id,))
            ).fetchone()
            if not row or row["state"] not in ("waiting", "stopped"):
                return "moved", {}
            n = await (
                await conn.execute(
                    """select
                         (select count(*) from sandbox where status in ('starting', 'active', 'stopping') and space_id is not null) as live,
                         (select count(*) from sandbox_session where state = any(%(holds)s) and background) as background,
                         (select count(*) from sandbox_session
                            where state = any(%(holds)s) and not background and started_by = %(who)s) as mine,
                         (select count(*) from sandbox_session where state = 'waiting' and waiting_for = 'all'
                            and waiting_until > now() and session_id <> %(me)s
                            and waiting_since < coalesce(%(since)s, now())) as ahead""",
                    {"holds": list(HOLDS_SANDBOX), "who": row["started_by"], "me": session_id, "since": row["waiting_since"]},
                )
            ).fetchone()
            if row["background"]:
                full = "background" if n["background"] >= max(1, limits.max_total // 2) else ""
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
                return "wait", {"for": full, "place": n["ahead"] + 1}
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
                json.dumps(handle), "ready" if ready else "active", sandbox_id,
            )
        )  # fmt: skip

    async def started(self, session_id: str, holder: str) -> bool:
        return bool(
            await self.one(
                """update sandbox_session set state = 'ready', switch_by = null, switch_until = null, last_used_at = now(),
                     stopped_at = null, cells = 0, variables = '{}', has_jobs = false, save_failures = 0
                   where session_id = %s and state = 'starting' and switch_by = %s returning 1 as ok""",
                session_id, holder,
            )
        )  # fmt: skip

    async def pick_idle(self, person: str, only_own: bool, holder: str, limits: Limits) -> dict | None:
        """The idle session that can best do without its sandbox, now switching to "saving"."""
        return await self.one(
            """update sandbox_session set state = 'saving', switch_by = %s, switch_until = now() + make_interval(secs => %s)
               where session_id = (
                 select s.session_id from sandbox_session s
                 where s.state in ('ready', 'idle') and not s.has_jobs
                   and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now())
                   and ((s.started_by = %s and s.last_used_at < now() - make_interval(secs => %s))
                        or (not %s and s.last_used_at < now() - make_interval(secs => %s)))
                 order by s.last_used_at limit 1 for update skip locked)
               returning *""",
            holder, limits.switch_seconds, person, limits.yield_own_minutes * 60, only_own, limits.yield_other_minutes * 60,
        )  # fmt: skip

    async def begin_stop(self, session_id: str, holder: str, seconds: float) -> dict | None:
        """Start putting a session away, unless someone is using it."""
        return await self.one(
            """update sandbox_session s set state = 'saving', switch_by = %s, switch_until = now() + make_interval(secs => %s)
               where session_id = %s and state in ('ready', 'busy', 'idle')
                 and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now())
               returning *""",
            holder, seconds, session_id,
        )  # fmt: skip

    async def pending_snapshot(self, session_id: str, holder: str, uri: str) -> bool:
        return bool(
            await self.one(
                """update sandbox_session set snapshot_pending = %s
                   where session_id = %s and state = 'saving' and switch_by = %s returning 1 as ok""",
                uri, session_id, holder,
            )
        )  # fmt: skip

    async def stopped(self, session_id: str, holder: str, snapshot: dict | None, notice: str) -> str | None:
        """The files are safe, or given up: let go of the sandbox. Returns the older snapshot to delete, "" if none, or
        None if the session was closed or taken over in the meantime."""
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
            keep = snapshot or {}
            await conn.execute(
                """update sandbox_session set state = 'stopped', stopped_at = now(), switch_by = null, switch_until = null,
                     cells = 0, variables = '{}', has_jobs = false, save_failures = 0, snapshot_pending = null,
                     notice = %s, notice_seq = notice_seq + 1,
                     snapshot_uri = %s, snapshot_sha = %s, snapshot_bytes = %s, snapshot_files = %s, snapshot_left_out = %s,
                     snapshot_at = case when %s::text is null then null else now() end
                   where session_id = %s""",
                (
                    notice, keep.get("uri"), keep.get("sha"), keep.get("bytes"), keep.get("files"), keep.get("left_out", []),
                    keep.get("uri"), session_id,
                ),
            )  # fmt: skip
            old = row["snapshot_uri"] or ""
            return old if old != keep.get("uri") else ""

    async def save_failed(self, session_id: str, holder: str) -> int:
        """Back to idle to try again later. Returns how often it has failed in a row."""
        row = await self.one(
            """update sandbox_session set state = 'idle', save_failures = save_failures + 1, switch_by = null, switch_until = null
               where session_id = %s and state = 'saving' and switch_by = %s returning save_failures""",
            session_id, holder,
        )  # fmt: skip
        return row["save_failures"] if row else 0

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
        """Take the sandbox away from its session for good. It is destroyed next, by us or by the clean-up."""
        await conn.execute("delete from sandbox_lease where session_id = %s", (row["session_id"],))
        await conn.execute("delete from sandbox_cell where session_id = %s", (row["session_id"],))
        await conn.execute("update sandbox_session set sandbox_id = null where session_id = %s", (row["session_id"],))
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
            await conn.execute("delete from sandbox_input where session_id = %s", (session_id,))
            await conn.execute("delete from sandbox_session_task where session_id = %s", (session_id,))
            await conn.execute(
                """update sandbox_session set state = 'closing', close_reason = %s, variables = '{}', cells = 0,
                     switch_by = null, switch_until = null, waiting_until = null where session_id = %s""",
                (reason, session_id),
            )
            return row

    async def closed(self, session_id: str) -> None:
        await self.one(
            """update sandbox_session set state = 'closed', closed_at = now(), snapshot_uri = null, snapshot_pending = null,
                 snapshot_sha = null, snapshot_left_out = '{}' where session_id = %s and state = 'closing'""",
            session_id,
        )

    # Sandboxes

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

    async def stopping(self, sandbox_id: str) -> None:
        await self.one(
            "update sandbox set status = 'stopping' where sandbox_id = %s and status in ('starting', 'ready', 'active')",
            sandbox_id,
        )

    async def released(self, sandbox_id: str) -> None:
        """Destroyed: the folder or container and everything in it are gone."""
        async with self.tx() as conn:
            await conn.execute("delete from sandbox_worker where sandbox_id = %s", (sandbox_id,))
            await conn.execute(
                "update sandbox set status = 'released', released_at = now() where sandbox_id = %s and status <> 'released'",
                (sandbox_id,),
            )

    async def event(self, sandbox_id: str | None, session_id: str, task_id: str, tool: str, detail: dict) -> None:
        if sandbox_id:
            await self.one(
                "insert into sandbox_event (sandbox_id, session_id, task_id, tool, detail) values (%s, %s, %s, %s, %s)",
                sandbox_id, session_id, task_id, tool, json.dumps(detail, default=str),
            )  # fmt: skip

    # Clean-up

    @asynccontextmanager
    async def only_one(self) -> AsyncIterator[bool]:
        """One server at a time does the clean-up. If it dies, its connection does too and the next one takes over."""
        conn = await connect(self.url)
        try:
            await conn.set_autocommit(True)
            row = await (await conn.execute("select pg_try_advisory_lock(%s) as mine", (_UPKEEP_LOCK,))).fetchone()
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
        return await self.all("select * from sandbox_session where state = any(%s) order by session_id", list(OPEN))

    async def unused(self, limits: Limits) -> list[dict]:
        """Running sessions that have been idle for too long, or whose sandbox is too old, and that nobody is using."""
        return await self.all(
            """select s.*, b.created_at < now() - make_interval(secs => %s) as too_old,
                      s.last_used_at < now() - make_interval(secs => %s) as job_over
               from sandbox_session s join sandbox b using (sandbox_id)
               where s.state in ('ready', 'idle')
                 and not exists (select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now())
                 and (s.last_used_at < now() - make_interval(secs => case when s.background then %s else %s end)
                      or b.created_at < now() - make_interval(secs => %s))
               order by s.last_used_at limit 50""",
            limits.max_age_hours * 3600, limits.job_minutes * 60,
            limits.background_idle_minutes * 60, limits.idle_minutes * 60, limits.max_age_hours * 3600,
        )  # fmt: skip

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
        return await self.all("select * from sandbox_session where state = 'closing' order by session_id limit 200")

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
            limits.switch_seconds * 2, limits.pool_minutes * 60, max(limits.idle_minutes, 5) * 60,
        )  # fmt: skip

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
            limits.pool_size, limits.max_total,
        )  # fmt: skip

    # Deliverables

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
