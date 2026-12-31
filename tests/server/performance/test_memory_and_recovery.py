from __future__ import annotations

import asyncio
from types import SimpleNamespace

import pytest


async def test_512mi_memory_bound_defaults_and_asset_prefetch_budget(monkeypatch):
    import importlib.util
    import sys

    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.office_worker import limits as ow_limits
    from sandbox_mcp.sessions.models import SessionLease
    from sandbox_mcp.tools.brand_assets import _resolve_pptx_brand_assets

    monkeypatch.delenv("CONCLAVE_OFFICE_MAX_CONCURRENT", raising=False)
    monkeypatch.delenv("CONCLAVE_OFFICE_MAX_CONCURRENT_WORKERS", raising=False)
    monkeypatch.delenv("CONCLAVE_EXPORT_AUDIT_CONCURRENCY", raising=False)
    spec = importlib.util.spec_from_file_location(
        "sandbox_mcp.office_worker.limits_fresh", ow_limits.__file__
    )
    fresh = importlib.util.module_from_spec(spec)
    monkeypatch.setitem(sys.modules, spec.name, fresh)
    spec.loader.exec_module(fresh)
    assert fresh.MAX_CONCURRENT_WORKERS == 2

    get_calls: list[str] = []

    class _FakeCore:
        async def artifact(self, aid: str, task_id: str = ""):
            return {
                "artifact_id": aid,
                "space_id": "sp1",
                "epoch": 1,
                "name": f"{aid}.png",
                "uri": f"file:///tmp/{aid}.png",
                "label_ids": [1],
                "size_bytes": 4_000_000,
            }

        async def record_reads(self, *_a, **_kw):
            return None

    class _FakeArtifacts:
        base = "file:///tmp"

        async def get(self, uri: str) -> bytes:
            get_calls.append(uri)
            return b"x" * 10

    class _FakeStore:
        url = "postgresql://unused"

    mcp_server = srv_mod.create(
        core=_FakeCore(),
        backend=SimpleNamespace(name="kubernetes"),
        store=_FakeStore(),
        artifacts=_FakeArtifacts(),
        snapshots=object(),
    )
    audit_sem = None
    for cell in mcp_server._tool_manager._tools["export"].fn.__closure__ or ():
        val = cell.cell_contents
        if isinstance(val, asyncio.Semaphore):
            audit_sem = val
    assert audit_sem is not None and audit_sem._value == 1

    call = SimpleNamespace(
        claims=SimpleNamespace(space="sp1", epoch=1, task_id="t1", root_task="t1"),
        permitted=[1],
    )
    held = SessionLease(
        session={"session_id": "ses_1", "state": "idle", "label_ids": [1]},
        sandbox={"sandbox_id": "sbx_1", "handle": {}},
        scope={},
        lease={"lease_id": "lse_1"},
    )
    with pytest.raises(ValueError, match="maximum aggregate size"):
        await _resolve_pptx_brand_assets(
            _FakeCore(),
            SimpleNamespace(name="kubernetes"),
            _FakeArtifacts(),
            call,
            held,
            template_path=None,
            template_artifact_id=None,
            brand=None,
            sections=[
                {"title": "S1", "image": {"artifact_id": "art_1"}},
                {"title": "S2", "image": {"artifact_id": "art_2"}},
                {"title": "S3", "image": {"artifact_id": "art_3"}},
            ],
        )
    assert get_calls == [], (
        f"expected zero blob downloads when aggregate declared size exceeds budget, got {get_calls}"
    )


@pytest.mark.asyncio
async def test_recover_dead_cached_sandbox_refuses_session_reset_and_cleans_up_lease_on_notice_error():
    """H-A + LOW 1: recovery must fail closed if session_id changed (Reset/Release) and never leak new_lease."""
    from types import SimpleNamespace

    from sandbox_mcp.sessions.manager import SessionManager
    from sandbox_mcp.sessions.models import SessionLease

    given_back: list[dict] = []

    class _FakeStore:
        async def session(self, sid):
            return {"session_id": sid, "state": "closed", "label_ids": [7]}

        async def lose_sandbox(self, *_a, **_kw):
            return True

        async def give_back(self, lease):
            given_back.append(lease)

    class _FakeBackend:
        async def destroy(self, _h):
            return None

    mgr = SessionManager(object(), _FakeBackend(), _FakeStore(), object())

    async def _acquire_new_session(*_a, **_kw):
        return (
            {"session_id": "ses_brand_new", "state": "ready", "label_ids": []},
            {"sandbox_id": "sbx_new", "handle": {}},
            {"lease_id": "lse_new"},
            {"control_key": "00" * 32, "generation": 1},
            False,
        )

    mgr._acquire_lease = _acquire_new_session
    call = SimpleNamespace(claims=SimpleNamespace(root_task="t1"))
    held = SessionLease(
        session={"session_id": "ses_old", "state": "idle", "label_ids": [7]},
        sandbox={"sandbox_id": "sbx_old", "handle": {}, "template": "python"},
        scope={"key": "k"},
        lease={"lease_id": "lse_old"},
    )
    with pytest.raises(RuntimeError, match="reset"):
        await mgr._recover_dead_cached_sandbox(call, held, [])
    assert given_back == [{"lease_id": "lse_new"}], "new lease must be given back when session was reset"
    assert held.session_id == "ses_old"

    given_back.clear()

    async def _acquire_same_session(*_a, **_kw):
        return (
            {"session_id": "ses_old", "state": "ready", "label_ids": [7]},
            {"sandbox_id": "sbx_new2", "handle": {}},
            {"lease_id": "lse_new2"},
            {"control_key": "00" * 32, "generation": 1},
            False,
        )

    async def _boom_notice(*_a, **_kw):
        raise RuntimeError("db blip")

    mgr._acquire_lease = _acquire_same_session
    mgr._take_notice = _boom_notice
    with pytest.raises(RuntimeError, match="db blip"):
        await mgr._recover_dead_cached_sandbox(call, held, [])
    assert given_back == [{"lease_id": "lse_new2"}], "new lease must not leak when _take_notice fails"
