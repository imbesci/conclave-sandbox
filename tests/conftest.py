"""Integration harness: a real core (session, policy, broker) and sandbox-mcp on the local backend.

Needs Postgres on CONCLAVE_TEST_PG (default postgresql://postgres@localhost:5432) and conclave-core next to this repo.
"""

from __future__ import annotations

import atexit
import contextlib
import os
import re
import shutil
import socket
import tempfile
import threading
import time
from pathlib import Path

import httpx
import psycopg
import pytest
import uvicorn

BASE = os.environ.get("CONCLAVE_TEST_PG", "postgresql://postgres@localhost:5432")
PREFIX = os.environ.get("CONCLAVE_TEST_DB", "conclave_sandbox_test")
if not re.fullmatch(r"conclave_sandbox_test[a-z0-9_]*", PREFIX):
    raise ValueError(f"CONCLAVE_TEST_DB must start with conclave_sandbox_test: {PREFIX!r}")
TOKEN = "test-token"

_REGISTERED_ROOTS: set[str] = set()
_REGISTERED_DIRS: set[str] = set()


def _unlock_and_rmtree(path: str) -> None:
    if not path or not os.path.exists(path):
        return
    for dirpath, dirnames, _ in os.walk(path, topdown=True, followlinks=False):
        with contextlib.suppress(OSError):
            os.chmod(dirpath, 0o700)
        for dn in dirnames:
            full = os.path.join(dirpath, dn)
            if not os.path.islink(full):
                with contextlib.suppress(OSError):
                    os.chmod(full, 0o700)
    shutil.rmtree(path, ignore_errors=True)


def cleanup_sandbox_root(root: str) -> None:
    """Stop every supervisor, runner, and sandboxed process under ``root`` and remove ``root`` cleanly."""
    _REGISTERED_ROOTS.discard(root)
    _REGISTERED_DIRS.discard(root)
    if not root or not os.path.exists(root):
        return
    from sandbox_mcp.backends.local.backend import LocalBackend

    backend = LocalBackend(root)
    root_path = Path(root)
    if root_path.is_dir():
        for entry in list(root_path.iterdir()):
            if entry.is_dir() and not entry.is_symlink() and not entry.name.startswith("."):
                with contextlib.suppress(Exception):
                    backend._stop_processes(backend.handle_for(entry.name))
    _unlock_and_rmtree(root)


def register_sandbox_root(root: str) -> str:
    _REGISTERED_ROOTS.add(root)
    return root


def register_temp_dir(path: str) -> str:
    _REGISTERED_DIRS.add(path)
    return path


def cleanup_temp_dir(path: str) -> None:
    _REGISTERED_DIRS.discard(path)
    _unlock_and_rmtree(path)


@atexit.register
def _cleanup_all_registered() -> None:
    for root in list(_REGISTERED_ROOTS):
        with contextlib.suppress(Exception):
            cleanup_sandbox_root(root)
    for d in list(_REGISTERED_DIRS):
        with contextlib.suppress(Exception):
            cleanup_temp_dir(d)


def _free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


class Served:
    def __init__(self, app, name: str) -> None:
        self.port = _free_port()
        self.url = f"http://127.0.0.1:{self.port}"
        self.server = uvicorn.Server(
            uvicorn.Config(app, host="127.0.0.1", port=self.port, log_level="warning")
        )
        self.thread = threading.Thread(target=self.server.run, name=name, daemon=True)
        self.thread.start()
        deadline = time.time() + 15
        while not self.server.started:
            if time.time() > deadline:
                raise RuntimeError(f"{name} did not start")
            time.sleep(0.02)

    def stop(self) -> None:
        self.server.should_exit = True
        self.thread.join(timeout=5)


def _fresh_db(name: str) -> str:
    with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
        conn.execute(f"drop database if exists {name} with (force)")
        conn.execute(f"create database {name}")
    return f"{BASE}/{name}"


@pytest.fixture(scope="session")
def stack():
    core_url = _fresh_db(f"{PREFIX}_core")
    state_url = _fresh_db(f"{PREFIX}_state")
    host = BASE.split("@", 1)[-1]
    broker_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-test-broker-"))
    artifact_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-test-art-"))
    sandbox_root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-test-root-"))
    os.environ.update(
        CONCLAVE_APP_DB_URL=core_url,
        CONCLAVE_SERVICE_AUTH="static",
        CONCLAVE_SERVICE_TOKEN=TOKEN,
        CONCLAVE_BROKER_KEY_FILE=os.path.join(broker_dir, "broker.pem"),
        CONCLAVE_MCP_AUDIENCE_BASE="https://mcp.conclave.test/",
        CONCLAVE_BROKER_ISSUER="https://broker.conclave.test",
        SANDBOX_DB_URL=f"postgresql://conclave_sandbox_mcp@{host}/{PREFIX}_state",
        CONCLAVE_ARTIFACT_BASE=f"file://{artifact_dir}",
        CONCLAVE_SANDBOX_BACKEND="local",
        CONCLAVE_SANDBOX_ROOT=sandbox_root,
        CONCLAVE_SANDBOX_MAX_TOTAL="24",
        CONCLAVE_SANDBOX_MAX_PER_PERSON="16",
        CONCLAVE_SANDBOX_POOL_SIZE="0",
    )
    from conclave_db import apply_migrations
    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations

    apply_migrations(core_url)
    apply_store_migrations(state_url, "sandbox_mcp")

    from broker_svc.app import app as broker_app
    from policy_svc.app import app as policy_app
    from session_svc.app import app as session_app

    served = {
        "session": Served(session_app, "session"),
        "policy": Served(policy_app, "policy"),
        "broker": Served(broker_app, "broker"),
    }
    os.environ.update(
        CONCLAVE_SESSION_URL=served["session"].url,
        CONCLAVE_POLICY_URL=served["policy"].url,
        CONCLAVE_BROKER_JWKS_URL=f"{served['broker'].url}/.well-known/jwks.json",
    )
    from conclave_mcp_kit.server import http_app
    from sandbox_mcp.server import create

    served["sandbox"] = Served(http_app(create()), "sandbox")
    try:
        yield served
    finally:
        for s in served.values():
            with contextlib.suppress(Exception):
                s.stop()
        cleanup_sandbox_root(sandbox_root)
        cleanup_temp_dir(artifact_dir)
        cleanup_temp_dir(broker_dir)


@pytest.fixture(scope="session")
def core(stack) -> httpx.Client:
    return httpx.Client(
        headers={"Authorization": f"Bearer {TOKEN}", "X-Conclave-Service": "tests"},
        timeout=30,
        limits=httpx.Limits(keepalive_expiry=4.0),
    )


@pytest.fixture(scope="session")
def world(core, stack) -> dict:
    s, p = stack["session"].url, stack["policy"].url
    for g in ["research", "credit", "deal-falcon", "wealth-clients"]:
        core.post(f"{s}/v1/groups", json={"group_id": g, "display_name": g}).raise_for_status()
    for pid, groups in {
        "ana": ["research", "credit", "deal-falcon"],
        "ben": ["research", "credit", "wealth-clients"],
    }.items():
        core.post(
            f"{s}/v1/principals",
            json={"principal_id": pid, "display_name": pid.title(), "barrier": "public", "groups": groups},
        ).raise_for_status()
    labels = {
        name: core.post(f"{p}/v1/labels:intern", json=body).json()["label_id"]
        for name, body in {
            "credit": {"all_of": ["credit"]},
            "research": {"any_of": ["research"]},
            "falcon": {"all_of": ["deal-falcon"]},
        }.items()
    }
    core.post(
        f"{s}/v1/agent-definitions", json={"role": "analyst", "version": 1, "tools": ["sandbox.*"]}
    ).raise_for_status()
    core.post(
        f"{s}/v1/spaces",
        json={"kind": "private", "name": "Room", "created_by": "ana", "members": ["ben"], "space_id": "room"},
    ).raise_for_status()
    return labels
