from __future__ import annotations

import contextlib
from types import SimpleNamespace

import pytest


async def test_server_out_skips_duplicate_record_reads_and_python_uses_manifest_paths():
    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.sessions.models import SaveReport, SessionLease

    record_reads_calls: list[list[dict]] = []
    list_files_calls = 0

    class FakeCore:
        async def record_reads(self, task_id: str, server: str, items: list[dict]) -> None:
            record_reads_calls.append(items)

        async def runtime_config(self, max_age: float = 0.0) -> dict:
            return {}

    class FakeBackend:
        async def get_file(self, handle, path, max_bytes=200_000):
            return b"hello world"

        async def list_files(self, handle, path="."):
            nonlocal list_files_calls
            list_files_calls += 1
            return [{"path": "from_exec.txt", "type": "file", "bytes": 10}]

    class FakeStore:
        url = "postgresql://unused"

        async def event(self, *a, **kw):
            return 1, None

        async def reported(self, *a, **kw):
            return None

    mcp_server = srv_mod.create(
        core=FakeCore(),
        backend=FakeBackend(),
        store=FakeStore(),
        artifacts=object(),
        snapshots=object(),
    )
    claims = SimpleNamespace(space="sp1", epoch=1, task_id="t1", root_task="t1", sub="ana")
    held = SessionLease(
        session={"session_id": "ses_1", "state": "idle", "label_ids": [10]},
        sandbox={"sandbox_id": "sbx_1", "handle": {}, "template": "python", "backend": "local"},
        scope={},
        lease={"lease_id": "lse_1"},
        synced_labels=frozenset({10}),
    )

    @contextlib.asynccontextmanager
    async def fake_use(*a, **kw):
        yield held

    async def fake_sync(call, h):
        h.synced_labels = frozenset({10})
        return [10]

    async def fake_taint(call, h, extra=None):
        return [10]

    async def fake_inputs(sid):
        return []

    async def fake_run_python(call, h, cell, cell_ref, code, timeout):
        return {
            "exit_code": 0,
            "stdout": "ok",
            "stderr": "",
            "result": "42",
            "timed_out": False,
            "stopped": "",
            "died": "",
            "variables": ["x"],
            "cells": 1,
            "seconds": 0.01,
            "notice": "",
            "save": SaveReport(state="saved", manifest_paths=("data/model.csv", "out/chart.png")),
        }

    mcp_server._sessions.use = fake_use
    mcp_server._sessions.sync_reads = fake_sync
    mcp_server._sessions.taint = fake_taint
    mcp_server._sessions.session_inputs = fake_inputs
    mcp_server._sessions.run_python = fake_run_python

    async def fake_check(_tool):
        return SimpleNamespace(claims=claims, permitted=[10])

    tools = {n: mcp_server._tool_manager._tools[n].fn for n in ("read_file", "python")}
    for fn in tools.values():
        for cell in fn.__closure__ or ():
            if cell.cell_contents.__class__.__name__ == "Guard":
                cell.cell_contents.check = fake_check

    r_read = await tools["read_file"](path="hello.txt")
    assert not r_read.is_error
    assert record_reads_calls == [], (
        f"expected zero duplicate record_reads for read_file, got {record_reads_calls}"
    )
    assert r_read.meta["conclave"]["label_ids"] == [10]

    r_py = await tools["python"](code="x = 42\nx")
    assert not r_py.is_error
    assert list_files_calls == 0, (
        "expected sandbox.python to derive inputs from manifest_paths without list_files()"
    )
    assert len(record_reads_calls) == 1
    assert record_reads_calls[0][0]["evidence"]["inputs"] == ["data/model.csv", "out/chart.png"]


async def test_k8s_exec_handshake_error_vs_midstream_and_store_pool_config(monkeypatch):
    from importlib import resources

    from kubernetes import stream as kubernetes_stream
    from sandbox_mcp.backends import ExecHandshakeError
    from sandbox_mcp.backends.kubernetes import KubernetesBackend
    from sandbox_mcp.store import connections

    kb = KubernetesBackend(namespace="sandboxes", pools={}, api=(None, None))
    monkeypatch.setattr(
        kb, "_exec_core", lambda: (SimpleNamespace(connect_get_namespaced_pod_exec=None), lambda: None)
    )

    def _fail_handshake(*_a, **_kw):
        raise RuntimeError("pod not found 404")

    monkeypatch.setattr(kubernetes_stream, "stream", _fail_handshake)
    with pytest.raises(ExecHandshakeError):
        await kb.run({"pod": "dead-pod", "namespace": "sandboxes"}, "echo hi", 10)

    class _MidStreamFail:
        sock = SimpleNamespace(ping=lambda: None)
        returncode = None

        def is_open(self):
            return True

        def update(self, timeout=0):
            raise OSError("connection reset mid-cell")

        def peek_stdout(self):
            return ""

        def peek_stderr(self):
            return ""

        def close(self):
            pass

    monkeypatch.setattr(kubernetes_stream, "stream", lambda *_a, **_kw: _MidStreamFail())
    with pytest.raises(OSError, match="connection reset mid-cell"):
        await kb.run({"pod": "live-pod", "namespace": "sandboxes"}, "echo hi", 10)

    captured_pools: list[dict] = []

    class _FakeAsyncPool:
        @staticmethod
        async def check_connection(conn):
            return None

        def __init__(self, conninfo, **kwargs):
            self.closed = False
            captured_pools.append({"conninfo": conninfo, **kwargs})

        async def open(self):
            return None

        async def close(self):
            self.closed = True

    monkeypatch.setattr(connections, "AsyncConnectionPool", _FakeAsyncPool)
    monkeypatch.setenv("CONCLAVE_SANDBOX_DB_POOL", "1")
    monkeypatch.delenv("CONCLAVE_STORE_IAM", raising=False)
    try:
        pool = await connections._pool_for("postgresql://u@host:5432/sandbox_test_check")
        assert pool is not None
        assert captured_pools[-1]["timeout"] == 5.0
        assert captured_pools[-1]["check"] is _FakeAsyncPool.check_connection
    finally:
        await connections.close_pools()

    mig_sql = resources.files("sandbox_mcp").joinpath("migrations/0006_perf_indexes.sql").read_text()
    assert "sandbox_session_open_last_task" in mig_sql
    assert "sandbox_session_open_owner_task" in mig_sql
