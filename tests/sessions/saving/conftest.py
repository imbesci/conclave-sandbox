from __future__ import annotations

import tempfile
import uuid

import psycopg
import pytest
from conclave_mcp_kit import ArtifactStore, CoreClient
from sandbox_mcp.backends.local.backend import LocalBackend
from sandbox_mcp.config import Limits
from sandbox_mcp.server import create
from sandbox_mcp.snapshots.store import SnapshotStore
from sandbox_mcp.store.store import SandboxStore

from tests.conftest import (
    BASE,
    Served,
    _fresh_db,
    cleanup_sandbox_root,
    cleanup_temp_dir,
    register_sandbox_root,
    register_temp_dir,
)


@pytest.fixture
def isolated_env(stack, world):
    """Create isolated Postgres sandbox DB + SnapshotStore, supporting 1 or 2 replicas."""
    cleanups: list[tuple[list[Served], str, list[str], list[str]]] = []

    def make(*, limits: Limits | None = None, replicas: int = 1, shared_root: bool = False):
        from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
        from conclave_mcp_kit.server import http_app as kit_http_app

        tag = uuid.uuid4().hex[:8]
        db_name = f"conclave_sandbox_imm_{tag}"
        admin_url = _fresh_db(db_name)
        apply_store_migrations(admin_url, "sandbox_mcp")
        host = BASE.split("@", 1)[-1]
        state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

        snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-imm-snap-"))
        temp_dirs = [snap_dir]
        roots: list[str] = []
        common_root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-imm-root-")) if shared_root else None
        if common_root:
            roots.append(common_root)

        servers = []
        served_list: list[Served] = []
        for idx in range(replicas):
            root = common_root or register_sandbox_root(tempfile.mkdtemp(prefix=f"sbx-imm-r{idx}-"))
            if not shared_root:
                roots.append(root)
            b = LocalBackend(root)
            snaps = SnapshotStore(f"file://{snap_dir}")
            snaps.base = f"file://{snap_dir}/sandbox-snapshots"
            srv = create(
                core=CoreClient("sandbox"),
                backend=b,
                store=SandboxStore(state_url),
                artifacts=ArtifactStore(),
                snapshots=snaps,
                limits=limits or Limits(pool_size=0),
            )
            served = Served(kit_http_app(srv), f"sandbox-imm-{tag}-{idx}")
            served_list.append(served)
            servers.append((served, srv._sessions, b, snaps, state_url))
        cleanups.append((served_list, db_name, roots, temp_dirs))
        return servers[0] if replicas == 1 else servers

    try:
        yield make
    finally:
        for served_list, db_name, roots, temp_dirs in cleanups:
            for s in served_list:
                s.stop()
            for r in roots:
                cleanup_sandbox_root(r)
            for d in temp_dirs:
                cleanup_temp_dir(d)
            with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
                conn.execute(f"drop database if exists {db_name} with (force)")
