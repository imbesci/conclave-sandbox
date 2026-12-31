"""The records behind sessions and sandboxes. Every step that two servers could race for is one short transaction here."""

from __future__ import annotations

import asyncio
import functools
import json
import os
import threading
import time
import uuid
import weakref
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from datetime import datetime
from typing import Any
from urllib.parse import urlparse

import psycopg
from conclave_mcp_kit.stores import connect
from psycopg.rows import dict_row

try:
    from psycopg_pool import AsyncConnectionPool
except ImportError:
    AsyncConnectionPool = None

from sandbox_mcp.config import Limits

OPEN = ("waiting", "starting", "ready", "busy", "idle", "saving", "stopped")
RUNNING = ("ready", "busy", "idle")
HOLDS_SANDBOX = ("starting", "ready", "busy", "idle", "saving")
_FOR_CORE = "event_id, task_id, session_id, session_kind, tool as event_kind, sandbox_id, parent_session_id, detail, at as occurred_at"
_CAPACITY_LOCK = 0x5A4D_0001
_UPKEEP_LOCK = 0x5A4D_0002


@dataclass(frozen=True, slots=True)
class SaveInfo:
    """Typed snapshot/save metadata fetched for ``save_workspace`` so unfetched columns cannot silently read as None."""

    session_id: str
    space_id: str
    epoch: int
    state: str
    sandbox_id: str | None
    background: bool
    has_jobs: bool
    save_seq: int
    save_state: str
    save_error: str
    unsaved_files: list[str]
    snapshot_uri: str | None
    snapshot_sha: str | None
    snapshot_bytes: int
    snapshot_files: int
    snapshot_manifest: dict[str, dict]
    workspace_mark: str = ""
    other_active_leases: bool = False


@dataclass(frozen=True, slots=True)
class LiveWorker:
    """Every live sandbox with a running supervisor, for server-wide heartbeating."""

    sandbox_id: str
    status: str
    handle: dict
    workspace_mark: str
    generation: int
    control_key: str
    session_id: str | None
    snapshot_uri: str | None
    snapshot_sha: str | None
    snapshot_files: int
    unreachable_since: datetime | None = None


@dataclass(frozen=True, slots=True)
class GcBlob:
    session_id: str
    sha256: str
    uri: str


@dataclass(frozen=True, slots=True)
class GcManifest:
    session_id: str
    uri: str


@dataclass(frozen=True, slots=True)
class WarmWorker:
    sandbox_id: str
    handle: dict
    generation: int
    control_key: str


@dataclass(frozen=True, slots=True)
class CellRecord:
    cell_ref: str
    code: str


def state_url() -> str:
    return os.environ.get(
        "SANDBOX_DB_URL", "postgresql://conclave_sandbox_mcp@localhost:5432/conclave_sandbox"
    )


def new_id(prefix: str) -> str:
    return f"{prefix}_{uuid.uuid4().hex[:16]}"


_IAM_TOKEN_LOCK = threading.Lock()
_IAM_TOKEN_CACHE: dict[tuple[str, int, str, str], tuple[str, float]] = {}
_IAM_TOKEN_TTL_SECONDS = 600.0

_LOOP_POOLS: weakref.WeakKeyDictionary[asyncio.AbstractEventLoop, dict[tuple[str, bool], Any]] = (
    weakref.WeakKeyDictionary()
)
_LOOP_LOCKS: weakref.WeakKeyDictionary[asyncio.AbstractEventLoop, asyncio.Lock] = weakref.WeakKeyDictionary()


@functools.cache
def _rds_client(region: str):
    import boto3

    return boto3.client("rds", region_name=region)


def _iam_token_cached(url: str) -> tuple[str | None, tuple[str, int, str, str]]:
    parsed = urlparse(url)
    region = os.environ.get("AWS_REGION", "us-east-1")
    key = (parsed.hostname or "", parsed.port or 5432, parsed.username or "", region)
    now = time.monotonic()
    with _IAM_TOKEN_LOCK:
        hit = _IAM_TOKEN_CACHE.get(key)
        if hit is not None and now < hit[1]:
            return hit[0], key
    return None, key


def _iam_kwargs_sync(url: str) -> dict[str, Any]:
    """On AWS (``CONCLAVE_STORE_IAM=1``) the password is a cached 10-minute RDS IAM token from the pod's role."""
    if os.environ.get("CONCLAVE_STORE_IAM") != "1":
        return {}
    token, key = _iam_token_cached(url)
    if token is None:
        host, port, user, region = key
        token = _rds_client(region).generate_db_auth_token(host, port, user, region)
        with _IAM_TOKEN_LOCK:
            _IAM_TOKEN_CACHE[key] = (token, time.monotonic() + _IAM_TOKEN_TTL_SECONDS)
    return {"password": token, "sslmode": "require"}


async def _iam_kwargs_async(url: str) -> dict[str, Any]:
    if os.environ.get("CONCLAVE_STORE_IAM") != "1":
        return {}
    token, _key = _iam_token_cached(url)
    if token is not None:
        return {"password": token, "sslmode": "require"}
    return await asyncio.to_thread(_iam_kwargs_sync, url)


def _evict_iam_token(url: str) -> None:
    parsed = urlparse(url)
    region = os.environ.get("AWS_REGION", "us-east-1")
    key = (parsed.hostname or "", parsed.port or 5432, parsed.username or "", region)
    with _IAM_TOKEN_LOCK:
        _IAM_TOKEN_CACHE.pop(key, None)


class _IamAsyncConnection(psycopg.AsyncConnection):
    """Supplies a cached RDS IAM auth token whenever the pool opens a fresh physical connection."""

    @classmethod
    async def connect(cls, conninfo: str = "", **kwargs: Any):
        iam = await _iam_kwargs_async(conninfo)
        try:
            return await super().connect(conninfo, **{**kwargs, **iam})
        except psycopg.OperationalError as exc:
            timeout_cls = getattr(psycopg.errors, "ConnectionTimeout", None)
            if not iam or (timeout_cls is not None and isinstance(exc, timeout_cls)):
                raise
            _evict_iam_token(conninfo)
            fresh_iam = await _iam_kwargs_async(conninfo)
            return await super().connect(conninfo, **{**kwargs, **fresh_iam})


def _pooling_enabled() -> bool:
    return AsyncConnectionPool is not None and os.environ.get("CONCLAVE_SANDBOX_DB_POOL", "1") != "0"


async def _pool_for(url: str) -> Any | None:
    if not _pooling_enabled():
        return None
    loop = asyncio.get_running_loop()
    use_iam = os.environ.get("CONCLAVE_STORE_IAM") == "1"
    pool_key = (url, use_iam)
    pools = _LOOP_POOLS.get(loop)
    if pools is not None and pool_key in pools and not pools[pool_key].closed:
        return pools[pool_key]
    lock = _LOOP_LOCKS.get(loop)
    if lock is None:
        lock = asyncio.Lock()
        _LOOP_LOCKS[loop] = lock
    async with lock:
        pools = _LOOP_POOLS.setdefault(loop, {})
        existing = pools.get(pool_key)
        if existing is not None and not existing.closed:
            return existing
        max_size = max(1, int(os.environ.get("CONCLAVE_SANDBOX_DB_POOL_MAX", "16")))
        min_size = min(max_size, max(0, int(os.environ.get("CONCLAVE_SANDBOX_DB_POOL_MIN", "1"))))
        conn_cls = _IamAsyncConnection if use_iam else psycopg.AsyncConnection
        pool_kwargs: dict[str, Any] = {
            "min_size": min_size,
            "max_size": max_size,
            "max_idle": 60.0,
            "timeout": 5.0,
            "kwargs": {
                "row_factory": dict_row,
                "connect_timeout": 5,
                "keepalives_idle": 5,
                "keepalives_interval": 5,
                "keepalives_count": 2,
                "tcp_user_timeout": 10000,
            },
            "connection_class": conn_cls,
            "open": False,
        }
        check_fn = getattr(AsyncConnectionPool, "check_connection", None)
        if check_fn is not None:
            pool_kwargs["check"] = check_fn
        pool = AsyncConnectionPool(url, **pool_kwargs)
        await pool.open()
        pools[pool_key] = pool
        return pool


async def close_pools() -> None:
    """Close every sandbox DB pool bound to the current event loop."""
    loop = asyncio.get_running_loop()
    pools = _LOOP_POOLS.pop(loop, None)
    if not pools:
        return
    for pool in pools.values():
        if not pool.closed:
            await pool.close()


class _Shared:
    """One connection for one tool call when pooling is disabled (CONCLAVE_SANDBOX_DB_POOL=0)."""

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

    async def close(self) -> None:
        """Close the persistent pool(s) for this store's URL on the running event loop."""
        loop = asyncio.get_running_loop()
        pools = _LOOP_POOLS.get(loop)
        if not pools:
            return
        for key in [k for k in list(pools) if k[0] == self.url]:
            pool = pools.pop(key, None)
            if pool is not None and not pool.closed:
                await pool.close()

    @asynccontextmanager
    async def one_connection(self) -> AsyncIterator[None]:
        """Reuse connections across statements in a tool call.

        When persistent pooling is active, each short ``tx()`` borrows and returns a warm pooled connection
        immediately so long-running Python cells never pin pool slots. When pooling is disabled
        (``CONCLAVE_SANDBOX_DB_POOL=0``), opens one connection for the block and closes it on exit.
        """
        if _pooling_enabled():
            yield
            return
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
        if shared is not None and shared.url == self.url:
            async with shared.lock:
                conn = await shared.get()
                async with conn.transaction():
                    yield conn
            return
        pool = await _pool_for(self.url)
        if pool is not None:
            async with pool.connection() as conn, conn.transaction():
                yield conn
            return
        conn = await connect(self.url)
        try:
            async with conn.transaction():
                yield conn
        finally:
            await conn.close()

    async def one(self, sql: str, *params: object) -> dict | None:
        async with self.tx() as conn:
            cur = await conn.execute(sql, params)
            return await cur.fetchone() if cur.description else None

    async def all(self, sql: str, *params: object) -> list[dict]:
        async with self.tx() as conn:
            return await (await conn.execute(sql, params)).fetchall()

    async def open_session(self, scope: dict, template: str = "python") -> dict:
        """The scope's session, made now if there is none. ``opened`` in the answer says whether it was."""
        kind = scope.get("session_kind") or ("run" if scope["background"] else "conversation")
        owner = scope.get("owner_task_id") or (scope["root_task_id"] if kind == "run" else None)
        opener = owner or scope["root_task_id"]
        async with self.tx() as conn:
            for _ in range(5):
                row = await (
                    await conn.execute(
                        "select * from sandbox_session where scope_key = %s and state = any(%s)",
                        (scope["key"], list(OPEN)),
                    )
                ).fetchone()
                if row:
                    return {**row, "opened": False}
                old = (
                    None
                    if kind == "sub"
                    else await (
                        await conn.execute(
                            """select * from sandbox b where root_task_id = %s and epoch = %s and space_id = %s and status = 'active'
                             and handle <> '{}' and not exists (select 1 from sandbox_session s where s.sandbox_id = b.sandbox_id)
                           for update skip locked""",
                            (scope["root_task_id"], scope["epoch"], scope["space_id"]),
                        )
                    ).fetchone()
                )
                row = await (
                    await conn.execute(
                        """insert into sandbox_session (session_id, scope_key, space_id, epoch, thread_root_id, root_task_id,
                             started_by, background, session_kind, owner_task_id, last_task_id, last_root_task_id, template, state,
                             sandbox_id, label_ids, reset_marker)
                           values (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                           on conflict (scope_key) where state not in ('closing', 'closed', 'failed') do nothing
                           returning *""",
                        (
                            new_id("ses"), scope["key"], scope["space_id"], scope["epoch"], scope["thread_root_id"],
                            scope["root_task_id"], scope["requested_by"], kind == "run", kind, owner, opener,
                            scope["root_task_id"], template,
                            "idle" if old else "waiting", old["sandbox_id"] if old else None,
                            old["label_ids"] if old else [], scope["reset_marker"],
                        ),
                    )
                ).fetchone()  # fmt: skip
                if row:
                    return {**row, "opened": True}
        raise RuntimeError("could not open a session")

    async def session(self, session_id: str) -> dict | None:
        return await self.one("select * from sandbox_session where session_id = %s", session_id)

    async def find(self, scope_key: str) -> dict | None:
        return await self.one(
            "select * from sandbox_session where scope_key = %s and state = any(%s)", scope_key, list(OPEN)
        )

    async def find_by_last_task(self, task_id: str) -> dict | None:
        """Best-effort hint lookup of an open session last used or owned by ``task_id``."""
        return await self.one(
            """select * from sandbox_session
               where state = any(%s) and (last_task_id = %s or owner_task_id = %s)
               order by last_used_at desc limit 1""",
            list(OPEN),
            task_id,
            task_id,
        )

    async def sandbox(self, sandbox_id: str | None) -> dict | None:
        return (
            await self.one("select * from sandbox where sandbox_id = %s", sandbox_id) if sandbox_id else None
        )

    async def mark_unreachable(self, sandbox_id: str, grace_seconds: float) -> bool:
        """Record the first moment a sandbox became unreachable; return True once it has stayed unknown past grace."""
        row = await self.one(
            """update sandbox
               set unreachable_since = coalesce(unreachable_since, now())
               where sandbox_id = %s
               returning (unreachable_since < now() - make_interval(secs => %s)) as gave_up""",
            sandbox_id,
            max(0.0, float(grace_seconds)),
        )
        return bool(row and row["gave_up"])

    async def clear_unreachable(self, sandbox_id: str) -> None:
        """Clear the unreachable timer once a sandbox answers a health check cleanly."""
        await self.one(
            "update sandbox set unreachable_since = null where sandbox_id = %s and unreachable_since is not null",
            sandbox_id,
        )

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

    async def add_input(
        self, session_id: str, artifact_id: str, name: str, path: str, label_ids: list[int]
    ) -> None:
        await self.one(
            """insert into sandbox_input (session_id, artifact_id, name, path, label_ids) values (%s, %s, %s, %s, %s)
               on conflict (session_id, artifact_id) do update set path = excluded.path""",
            session_id,
            artifact_id,
            name[:300],
            path[:500],
            sorted(set(label_ids)),
        )

    async def copy_inputs(self, from_session_id: str, to_session_id: str) -> None:
        """Whatever was loaded into one session now counts as loaded into the other. What it has already stays as it is."""
        await self.one(
            """insert into sandbox_input (session_id, artifact_id, name, path, label_ids)
               select %s, artifact_id, name, path, label_ids from sandbox_input where session_id = %s
               on conflict (session_id, artifact_id) do nothing""",
            to_session_id,
            from_session_id,
        )

    async def set_seed(self, session_id: str, parent_session_id: str, seed_seq: int) -> None:
        await self.one(
            "update sandbox_session set parent_session_id = %s, seed_seq = %s where session_id = %s",
            parent_session_id,
            seed_seq,
            session_id,
        )

    async def unrecorded(self, session_id: str, root_task_id: str) -> tuple[list[int], list[dict], int]:
        """What entered the session that core has no record of for this task tree: labels, inputs, and the last notice seen."""
        labels, inputs, notice_seen, _, _ = await self.unrecorded_with_state(session_id, root_task_id)
        return labels, inputs, notice_seen

    async def unrecorded_with_state(
        self, session_id: str, root_task_id: str
    ) -> tuple[list[int], list[dict], int, str, list[int]]:
        """Like ``unrecorded``, also returning current session ``(state, all_label_ids)`` in the same transaction."""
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
            sess_row = await (
                await conn.execute(
                    "select state, label_ids from sandbox_session where session_id = %s", (session_id,)
                )
            ).fetchone()
            if not sess_row:
                raise LookupError(session_id)
            all_labels = list(sess_row["label_ids"] or [])
            seen_labels = set(seen["label_ids"] or [])
            missing_labels = sorted(l for l in all_labels if l not in seen_labels)
            inputs = await (
                await conn.execute(
                    "select * from sandbox_input where session_id = %s and artifact_id <> all(%s) order by at",
                    (session_id, seen["inputs"]),
                )
            ).fetchall()
            return missing_labels, inputs, int(seen["notice_seen"]), str(sess_row["state"]), all_labels

    async def recorded(
        self, session_id: str, root_task_id: str, labels: list[int], inputs: list[str]
    ) -> None:
        await self.one(
            """update sandbox_session_task set
                 label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l),
                 inputs = array(select distinct i from unnest(inputs || %s::text[]) as i)
               where session_id = %s and root_task_id = %s""",
            labels,
            inputs,
            session_id,
            root_task_id,
        )

    async def notice_seen(self, session_id: str, root_task_id: str, seq: int) -> None:
        await self.one(
            "update sandbox_session_task set notice_seen = greatest(notice_seen, %s) where session_id = %s and root_task_id = %s",
            seq,
            session_id,
            root_task_id,
        )

    async def set_notice(self, session_id: str, text: str) -> None:
        """Something was lost: every question that uses the session from now on is told, once."""
        await self.one(
            "update sandbox_session set notice = %s, notice_seq = notice_seq + 1 where session_id = %s",
            text,
            session_id,
        )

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

    async def save_failed(
        self,
        session_id: str,
        holder: str,
        *,
        error: str = "",
        unsaved: list[str] | None = None,
        state: str = "failed",
    ) -> int:
        """Back to idle to keep the sandbox alive until storage recovers or hard limits expire."""
        row = await self.one(
            """update sandbox_session set state = 'idle', save_failures = save_failures + 1,
                 switch_by = null, switch_until = null,
                 save_state = %s, save_error = %s,
                 unsaved_files = case when %s::text[] is null then unsaved_files else %s::text[] end
               where session_id = %s and state = 'saving' and switch_by = %s returning save_failures""",
            state,
            error[:500],
            list(unsaved) if unsaved is not None else None,
            list(unsaved[:100]) if unsaved is not None else None,
            session_id,
            holder,
        )
        return row["save_failures"] if row else 0

    async def save_info(
        self,
        session_id: str,
        *,
        exclude_lease_id: str | None = None,
        check_other_leases: bool = False,
    ) -> SaveInfo | None:
        if check_other_leases:
            row = await self.one(
                """select s.session_id, s.space_id, s.epoch, s.state, s.sandbox_id, s.background, s.has_jobs,
                          s.save_seq, s.save_state, s.save_error, s.unsaved_files, s.snapshot_uri, s.snapshot_sha,
                          s.snapshot_bytes, s.snapshot_files, s.snapshot_manifest,
                          coalesce(w.workspace_mark, '') as workspace_mark,
                          exists (
                            select 1 from sandbox_lease l
                            where l.session_id = s.session_id and l.expires_at > now() and l.kind <> 'saved'
                              and (%s::text is null or l.lease_id <> %s)
                          ) as other_active_leases
                   from sandbox_session s
                   left join sandbox_worker w on w.sandbox_id = s.sandbox_id
                   where s.session_id = %s""",
                exclude_lease_id,
                exclude_lease_id,
                session_id,
            )
        else:
            row = await self.one(
                """select s.session_id, s.space_id, s.epoch, s.state, s.sandbox_id, s.background, s.has_jobs,
                          s.save_seq, s.save_state, s.save_error, s.unsaved_files, s.snapshot_uri, s.snapshot_sha,
                          s.snapshot_bytes, s.snapshot_files, s.snapshot_manifest,
                          coalesce(w.workspace_mark, '') as workspace_mark
                   from sandbox_session s
                   left join sandbox_worker w on w.sandbox_id = s.sandbox_id
                   where s.session_id = %s""",
                session_id,
            )
        if not row:
            return None
        raw_manifest = row["snapshot_manifest"] or {}
        manifest = json.loads(raw_manifest) if isinstance(raw_manifest, str) else dict(raw_manifest)
        return SaveInfo(
            session_id=str(row["session_id"]),
            space_id=str(row["space_id"]),
            epoch=int(row["epoch"]),
            state=str(row["state"]),
            sandbox_id=str(row["sandbox_id"]) if row["sandbox_id"] is not None else None,
            background=bool(row["background"]),
            has_jobs=bool(row["has_jobs"]),
            save_seq=int(row["save_seq"] or 0),
            save_state=str(row["save_state"] or "none"),
            save_error=str(row["save_error"] or ""),
            unsaved_files=list(row["unsaved_files"] or []),
            snapshot_uri=str(row["snapshot_uri"]) if row["snapshot_uri"] is not None else None,
            snapshot_sha=str(row["snapshot_sha"]) if row["snapshot_sha"] is not None else None,
            snapshot_bytes=int(row["snapshot_bytes"] or 0),
            snapshot_files=int(row["snapshot_files"] or 0),
            snapshot_manifest=manifest,
            workspace_mark=str(row["workspace_mark"] or ""),
            other_active_leases=bool(row.get("other_active_leases", False)),
        )

    async def other_active_leases(self, session_id: str, exclude_lease_id: str | None = None) -> bool:
        """Whether another live tool call may be writing in this session right now. Copying its saved files isn't."""
        row = await self.one(
            """select exists (
                 select 1 from sandbox_lease
                 where session_id = %s and expires_at > now() and kind <> 'saved'
                   and (%s::text is null or lease_id <> %s)
               ) as busy""",
            session_id,
            exclude_lease_id,
            exclude_lease_id,
        )
        return bool(row and row["busy"])

    async def register_blob(self, session_id: str, sha256: str, uri: str, size: int) -> None:
        await self.one(
            """insert into sandbox_object (session_id, uri, kind, sha256, bytes, uploaded, last_ref_seq, last_used_at)
               values (%s, %s, 'blob', %s, %s, false, 0, now())
               on conflict (session_id, uri) do update set last_used_at = now(), bytes = excluded.bytes""",
            session_id,
            uri,
            sha256,
            int(size),
        )

    async def register_blobs(self, session_id: str, blobs: list[tuple[str, str, int]]) -> None:
        """Batch-register ``[(sha256, uri, size), ...]`` in one transaction before uploading."""
        if not blobs:
            return
        async with self.tx() as conn, conn.cursor() as cur:
            await cur.executemany(
                """insert into sandbox_object (session_id, uri, kind, sha256, bytes, uploaded, last_ref_seq, last_used_at)
                   values (%s, %s, 'blob', %s, %s, false, 0, now())
                   on conflict (session_id, uri) do update set last_used_at = now(), bytes = excluded.bytes""",
                [(session_id, uri, sha, int(size)) for sha, uri, size in blobs],
            )

    async def mark_blob_uploaded(self, session_id: str, uri: str) -> None:
        await self.one(
            """update sandbox_object set uploaded = true, last_used_at = now()
               where session_id = %s and uri = %s and kind = 'blob'""",
            session_id,
            uri,
        )

    async def mark_blobs_uploaded(self, session_id: str, uris: list[str]) -> None:
        if not uris:
            return
        await self.one(
            """update sandbox_object set uploaded = true, last_used_at = now()
               where session_id = %s and uri = any(%s) and kind = 'blob'""",
            session_id,
            list(set(uris)),
        )

    async def invalidate_blob(self, session_id: str, uri: str) -> None:
        """Mark a vanished storage object not uploaded so it will be re-uploaded and GC'd."""
        await self.one(
            "update sandbox_object set uploaded = false where session_id = %s and uri = %s and kind = 'blob'",
            session_id,
            uri,
        )

    async def invalidate_blobs(self, session_id: str, uris: list[str]) -> None:
        if not uris:
            return
        await self.one(
            "update sandbox_object set uploaded = false where session_id = %s and uri = any(%s) and kind = 'blob'",
            session_id,
            list(set(uris)),
        )

    async def existing_blobs(self, session_id: str, shas: list[str]) -> dict[str, str]:
        """Map ``sha256 -> uri`` for blobs durably uploaded for this session, touching ``last_used_at``."""
        if not shas:
            return {}
        rows = await self.all(
            """update sandbox_object set last_used_at = now()
               where session_id = %s and kind = 'blob' and sha256 = any(%s) and uploaded
               returning sha256, uri, last_ref_seq, created_at""",
            session_id,
            list(set(shas)),
        )
        rows.sort(key=lambda r: (int(r.get("last_ref_seq") or 0), r.get("created_at")))
        return {r["sha256"]: r["uri"] for r in rows}

    async def register_manifest(self, session_id: str, uri: str, save_seq: int) -> None:
        await self.one(
            """insert into sandbox_object (session_id, uri, kind, save_seq) values (%s, %s, 'manifest', %s)
               on conflict (session_id, uri) do nothing""",
            session_id,
            uri,
            int(save_seq),
        )

    async def commit_save(
        self,
        session_id: str,
        sandbox_id: str,
        expected_seq: int,
        *,
        manifest_uri: str,
        manifest_sha: str,
        manifest_files: dict[str, dict],
        total_bytes: int,
        unsaved_files: list[str],
        save_state: str,
        save_error: str,
        referenced_uris: list[str],
    ) -> tuple[str, int]:
        """Atomically switch the session's live manifest pointer if ``save_seq`` and ``sandbox_id`` still match.

        Returns ``("ok", new_seq)``, ``("conflict", current_seq)``, or ``("moved", 0)``.
        """
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    "select state, sandbox_id, save_seq from sandbox_session where session_id = %s for update",
                    (session_id,),
                )
            ).fetchone()
            if not row or row["state"] not in HOLDS_SANDBOX or row["sandbox_id"] != sandbox_id:
                return "moved", 0
            cur_seq = int(row["save_seq"])
            if cur_seq != int(expected_seq):
                return "conflict", cur_seq
            new_seq = cur_seq + 1
            await conn.execute(
                """update sandbox_session set
                     save_seq = %s, save_state = %s, save_error = %s, unsaved_files = %s,
                     snapshot_uri = %s, snapshot_sha = %s, snapshot_bytes = %s, snapshot_files = %s,
                     snapshot_left_out = %s, snapshot_manifest = %s::jsonb, snapshot_at = now(),
                     save_failures = 0
                   where session_id = %s""",
                (
                    new_seq,
                    save_state,
                    save_error[:500],
                    list(unsaved_files[:100]),
                    manifest_uri,
                    manifest_sha,
                    int(total_bytes),
                    len(manifest_files),
                    list(unsaved_files[:100]),
                    json.dumps(manifest_files),
                    session_id,
                ),
            )
            if referenced_uris:
                await conn.execute(
                    """update sandbox_object set last_ref_seq = %s, last_used_at = now()
                       where session_id = %s and kind = 'blob' and uri = any(%s)""",
                    (new_seq, session_id, list(set(referenced_uris))),
                )
            return "ok", new_seq

    async def clear_broken_snapshot(self, session_id: str) -> None:
        """Clear an unrecoverable snapshot pointer so future restores start cleanly."""
        await self.one(
            """update sandbox_session set
                 snapshot_uri = null, snapshot_sha = null, snapshot_bytes = 0, snapshot_files = 0,
                 snapshot_manifest = '{}'::jsonb, snapshot_left_out = '{}',
                 save_state = 'none', save_error = '', unsaved_files = '{}'
               where session_id = %s""",
            session_id,
        )

    async def record_save_failure(
        self, session_id: str, sandbox_id: str, error: str, unsaved_files: list[str]
    ) -> None:
        await self.one(
            """update sandbox_session set
                 save_state = 'failed', save_error = %s, unsaved_files = %s, save_failures = save_failures + 1
               where session_id = %s and sandbox_id = %s and state = any(%s)""",
            error[:500],
            list(unsaved_files[:100]),
            session_id,
            sandbox_id,
            list(HOLDS_SANDBOX),
        )

    async def session_objects(self, session_id: str) -> list[str]:
        """Every blob, manifest, and legacy snapshot URI still tracked for this session."""
        objects = await self.all(
            "select uri from sandbox_object where session_id = %s order by kind = 'blob', created_at",
            session_id,
        )
        sess = await self.one(
            "select snapshot_uri, snapshot_pending from sandbox_session where session_id = %s", session_id
        )
        seen: list[str] = []
        known: set[str] = set()
        for row in objects:
            u = row.get("uri")
            if u and u not in known:
                known.add(u)
                seen.append(u)
        if sess:
            for col in ("snapshot_uri", "snapshot_pending"):
                u = sess.get(col)
                if u and u not in known:
                    known.add(u)
                    seen.append(u)
        return seen

    async def delete_session_object(self, session_id: str, uri: str) -> None:
        """Drop DB tracking for one storage object ONLY after the object itself has been deleted."""
        await self.delete_session_objects(session_id, [uri])

    async def delete_session_objects(self, session_id: str, uris: list[str]) -> None:
        """Drop DB tracking for a batch of storage objects ONLY after storage deletion succeeded."""
        if not uris:
            return
        unique = list(dict.fromkeys(uris))
        async with self.tx() as conn:
            await conn.execute(
                "delete from sandbox_object where session_id = %s and uri = any(%s)",
                (session_id, unique),
            )
            await conn.execute(
                """update sandbox_session set
                     snapshot_uri = case when snapshot_uri = any(%s) then null else snapshot_uri end,
                     snapshot_pending = case when snapshot_pending = any(%s) then null else snapshot_pending end
                   where session_id = %s and state = 'closing'""",
                (unique, unique, session_id),
            )

    async def claim_gc_blobs(self, grace_seconds: float, limit: int = 200) -> list[GcBlob]:
        """Unreferenced or uncommitted blobs past ``grace_seconds``: marked ``uploaded=false`` first so no save reuses them."""
        async with self.tx() as conn:
            rows = await (
                await conn.execute(
                    """update sandbox_object b set uploaded = false
                       from sandbox_session s
                       where b.session_id = s.session_id
                         and b.kind = 'blob'
                         and (b.last_ref_seq = 0 or b.last_ref_seq < s.save_seq)
                         and b.last_used_at < now() - make_interval(secs => %s)
                         and s.state not in ('starting', 'saving')
                         and not exists (
                           select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now()
                         )
                         and b.ctid in (
                           select b2.ctid from sandbox_object b2 join sandbox_session s2 using (session_id)
                           where b2.kind = 'blob'
                             and (b2.last_ref_seq = 0 or b2.last_ref_seq < s2.save_seq)
                             and b2.last_used_at < now() - make_interval(secs => %s)
                             and s2.state not in ('starting', 'saving')
                             and not exists (
                               select 1 from sandbox_lease l where l.session_id = s2.session_id and l.expires_at > now()
                             )
                           limit %s
                         )
                       returning b.session_id, b.sha256, b.uri""",
                    (grace_seconds, grace_seconds, limit),
                )
            ).fetchall()
            return [
                GcBlob(session_id=str(r["session_id"]), sha256=str(r["sha256"]), uri=str(r["uri"]))
                for r in rows
            ]

    async def delete_blob_record(self, session_id: str, uri: str) -> None:
        await self.one(
            "delete from sandbox_object where session_id = %s and uri = %s and kind = 'blob' and not uploaded",
            session_id,
            uri,
        )

    async def delete_blob_records(self, items: list[tuple[str, str]]) -> None:
        if not items:
            return
        async with self.tx() as conn, conn.cursor() as cur:
            await cur.executemany(
                "delete from sandbox_object where session_id = %s and uri = %s and kind = 'blob' and not uploaded",
                items,
            )

    async def gc_manifests(self, grace_seconds: float, limit: int = 200) -> list[GcManifest]:
        rows = await self.all(
            """select m.session_id, m.uri from sandbox_object m
               join sandbox_session s using (session_id)
               where m.kind = 'manifest'
                 and m.uri <> coalesce(s.snapshot_uri, '')
                 and m.created_at < now() - make_interval(secs => %s)
                 and s.state not in ('starting', 'saving')
                 and not exists (
                   select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now()
                 )
               order by m.created_at limit %s""",
            grace_seconds,
            limit,
        )
        return [GcManifest(session_id=str(r["session_id"]), uri=str(r["uri"])) for r in rows]

    async def delete_manifest_record(self, session_id: str, uri: str) -> None:
        await self.one(
            "delete from sandbox_object where session_id = %s and uri = %s and kind = 'manifest'",
            session_id,
            uri,
        )

    async def delete_manifest_records(self, items: list[tuple[str, str]]) -> None:
        if not items:
            return
        async with self.tx() as conn, conn.cursor() as cur:
            await cur.executemany(
                "delete from sandbox_object where session_id = %s and uri = %s and kind = 'manifest'",
                items,
            )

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
