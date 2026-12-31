from __future__ import annotations

import asyncio
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager

import psycopg
from conclave_mcp_kit.stores import connect

from sandbox_mcp.store.blob_records import BlobRecords
from sandbox_mcp.store.clean_sandboxes import CleanSandboxes
from sandbox_mcp.store.connections import (
    _LOOP_POOLS,
    _SHARED,
    _pool_for,
    _pooling_enabled,
    _Shared,
    state_url,
)
from sandbox_mcp.store.garbage import GarbageCollection
from sandbox_mcp.store.input_records import InputRecords
from sandbox_mcp.store.leases import Leases
from sandbox_mcp.store.lifecycle import Lifecycle
from sandbox_mcp.store.python_records import PythonRecords
from sandbox_mcp.store.save_records import SaveRecords
from sandbox_mcp.store.session_records import SessionRecords
from sandbox_mcp.store.upkeep import UpkeepRecords


class SandboxStore(
    SessionRecords,
    Leases,
    InputRecords,
    PythonRecords,
    Lifecycle,
    SaveRecords,
    BlobRecords,
    GarbageCollection,
    UpkeepRecords,
    CleanSandboxes,
):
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
