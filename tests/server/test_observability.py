"""Observability tests for conclave-sandbox: control-plane tracing stays isolated from untrusted sandbox envs."""

from __future__ import annotations

from conclave_mcp_kit.server import build_server, http_app
from conclave_telemetry import setup_telemetry, start_span
from sandbox_mcp.backends.local.backend import LocalBackend
from sandbox_mcp.office_worker.requests import _sanitized_worker_env
from sandbox_mcp.py_worker.messages import KEEP_ENV
from starlette.testclient import TestClient


def test_untrusted_sandbox_envs_never_receive_platform_trace_context(tmp_path, monkeypatch):
    """M9: Untrusted sandbox code & disposable workers must not receive spoofable/unused trace env vars."""
    setup_telemetry(
        "conclave-sandbox-test", instrument_httpx=False, instrument_psycopg=False, instrument_botocore=False
    )
    backend = LocalBackend(root=str(tmp_path))
    with start_span("sandbox.exec"):
        env = backend._env(str(tmp_path))
        assert "TRACEPARENT" not in env
        assert "TRACESTATE" not in env

    assert "TRACEPARENT" not in KEEP_ENV
    assert "TRACESTATE" not in KEEP_ENV
    monkeypatch.setenv("TRACEPARENT", "00-6952be24aabbccddeeff001122334455-0102030405060708-01")
    monkeypatch.setenv("TRACESTATE", "sbx=1")
    worker_env = _sanitized_worker_env()
    assert "TRACEPARENT" not in worker_env
    assert "TRACESTATE" not in worker_env


def test_sandbox_mcp_http_propagates_w3c_traceparent():
    tid = "6952be24112233445566778899aabbcc"
    tp = f"00-{tid}-0102030405060708-01"
    srv = build_server("sandbox", "test", jwks={"keys": []})
    client = TestClient(http_app(srv))
    r = client.get("/healthz", headers={"traceparent": tp})
    assert r.status_code == 200
    assert r.headers["x-trace-id"] == tid
