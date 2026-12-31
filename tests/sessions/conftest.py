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
def custom_sandbox(stack):
    """Spin up an isolated sandbox-mcp server with its own state DB, Limits, root dir, and snapshot dir."""
    started: list[tuple[Served, str, str, str]] = []

    def make(*, limits: Limits | None = None, backend: LocalBackend | None = None):
        from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
        from conclave_mcp_kit.server import http_app as kit_http_app

        tag = uuid.uuid4().hex[:8]
        db_name = f"conclave_sandbox_custom_{tag}"
        admin_url = _fresh_db(db_name)
        apply_store_migrations(admin_url, "sandbox_mcp")
        host = BASE.split("@", 1)[-1]
        state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

        root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-root-"))
        snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-snap-"))
        b = backend or LocalBackend(root)
        snaps = SnapshotStore(f"file://{snap_dir}")
        snaps.base = f"file://{snap_dir}/sandbox-snapshots"
        srv = create(
            core=CoreClient("sandbox"),
            backend=b,
            store=SandboxStore(state_url),
            artifacts=ArtifactStore(),
            snapshots=snaps,
            limits=limits or Limits(),
        )
        served = Served(kit_http_app(srv), f"sandbox-custom-{tag}")
        started.append((served, db_name, str(b.root), snap_dir))
        if str(b.root) != root:
            register_sandbox_root(str(b.root))
        return served, srv._sessions, b, snaps, state_url

    try:
        yield make
    finally:
        for s, db_name, root_dir, snap_dir in started:
            s.stop()
            cleanup_sandbox_root(root_dir)
            cleanup_temp_dir(snap_dir)
            with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
                conn.execute(f"drop database if exists {db_name} with (force)")
