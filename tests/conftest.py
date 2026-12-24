"""Integration harness: a real core (session, policy, broker) and sandbox-mcp on the local backend.

Needs Postgres on CONCLAVE_TEST_PG (default postgresql://postgres@localhost:5432) and conclave-core next to this repo.
"""

from __future__ import annotations

import os
import socket
import tempfile
import threading
import time

import httpx
import psycopg
import pytest
import uvicorn

BASE = os.environ.get("CONCLAVE_TEST_PG", "postgresql://postgres@localhost:5432")
PREFIX = "conclave_sandbox_test"
TOKEN = "test-token"


def _free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


class Served:
    def __init__(self, app, name: str) -> None:
        self.port = _free_port()
        self.url = f"http://127.0.0.1:{self.port}"
        self.server = uvicorn.Server(uvicorn.Config(app, host="127.0.0.1", port=self.port, log_level="warning"))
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
    os.environ.update(
        CONCLAVE_APP_DB_URL=core_url,
        CONCLAVE_SERVICE_AUTH="static",
        CONCLAVE_SERVICE_TOKEN=TOKEN,
        CONCLAVE_BROKER_KEY_FILE=os.path.join(tempfile.mkdtemp(), "broker.pem"),
        CONCLAVE_MCP_AUDIENCE_BASE="https://mcp.conclave.test/",
        CONCLAVE_BROKER_ISSUER="https://broker.conclave.test",
        SANDBOX_DB_URL=f"postgresql://conclave_sandbox_mcp@{host}/{PREFIX}_state",
        CONCLAVE_ARTIFACT_BASE=f"file://{tempfile.mkdtemp()}",
        CONCLAVE_SANDBOX_BACKEND="local",
        CONCLAVE_SANDBOX_ROOT=tempfile.mkdtemp(),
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

    served = {"session": Served(session_app, "session"), "policy": Served(policy_app, "policy"), "broker": Served(broker_app, "broker")}
    os.environ.update(
        CONCLAVE_SESSION_URL=served["session"].url,
        CONCLAVE_POLICY_URL=served["policy"].url,
        CONCLAVE_BROKER_JWKS_URL=f"{served['broker'].url}/.well-known/jwks.json",
    )
    from conclave_mcp_kit.server import http_app
    from sandbox_mcp.server import create

    served["sandbox"] = Served(http_app(create()), "sandbox")
    yield served
    for s in served.values():
        s.stop()


@pytest.fixture(scope="session")
def core(stack) -> httpx.Client:
    return httpx.Client(headers={"Authorization": f"Bearer {TOKEN}", "X-Conclave-Service": "tests"}, timeout=30)


@pytest.fixture(scope="session")
def world(core, stack) -> dict:
    s, p = stack["session"].url, stack["policy"].url
    for g in ["research", "credit", "deal-falcon", "wealth-clients"]:
        core.post(f"{s}/v1/groups", json={"group_id": g, "display_name": g}).raise_for_status()
    for pid, groups in {"ana": ["research", "credit", "deal-falcon"], "ben": ["research", "credit", "wealth-clients"]}.items():
        core.post(f"{s}/v1/principals", json={"principal_id": pid, "display_name": pid.title(), "barrier": "public", "groups": groups}).raise_for_status()
    labels = {
        name: core.post(f"{p}/v1/labels:intern", json=body).json()["label_id"]
        for name, body in {"credit": {"all_of": ["credit"]}, "research": {"any_of": ["research"]}, "falcon": {"all_of": ["deal-falcon"]}}.items()
    }
    core.post(f"{s}/v1/agent-definitions", json={"role": "analyst", "version": 1, "tools": ["sandbox.*"]}).raise_for_status()
    core.post(f"{s}/v1/spaces", json={"kind": "private", "name": "Room", "created_by": "ana", "members": ["ben"], "space_id": "room"}).raise_for_status()
    return labels
