"""The records behind sessions and sandboxes. Every step that two servers could race for is one short transaction here."""

from __future__ import annotations

import asyncio
import functools
import os
import threading
import time
import weakref
from contextvars import ContextVar
from typing import Any
from urllib.parse import urlparse

import psycopg
from conclave_mcp_kit.stores import connect
from psycopg.rows import dict_row

try:
    from psycopg_pool import AsyncConnectionPool
except ImportError:
    AsyncConnectionPool = None


def state_url() -> str:
    return os.environ.get(
        "SANDBOX_DB_URL", "postgresql://conclave_sandbox_mcp@localhost:5432/conclave_sandbox"
    )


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
