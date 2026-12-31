from __future__ import annotations

import asyncio
import contextlib
from types import SimpleNamespace

import pytest


async def test_worker_probes_cuts_renewals_and_garbage_collection():
    from sandbox_mcp.backends import ExecHandshakeError
    from sandbox_mcp.config import Limits
    from sandbox_mcp.sessions.manager import SessionManager
    from sandbox_mcp.sessions.models import SaveReport, SessionLease
    from sandbox_mcp.worker import WorkerCut

    alive_calls: list[str] = []
    after_cut_calls: list[tuple[str, str]] = []
    renew_calls: list[str] = []

    class _Core:
        async def sandbox_scope(self, task_id: str, label_ids: list[int]) -> dict:
            return {
                "key": "chat:sp1:e1",
                "space_id": "sp1",
                "epoch": 1,
                "thread_root_id": None,
                "root_task_id": task_id,
                "requested_by": "ana",
                "background": False,
                "session_kind": "conversation",
                "owner_task_id": None,
                "running": True,
                "revoked": False,
                "allowed": True,
                "reset_marker": 0,
            }

        async def check_sandbox_scopes(self, refs: list[dict]) -> list[dict]:
            return [{"alive": True, "running": True, "reset_marker": 0} for _ in refs]

        async def record_sandbox_audit(self, **kw) -> None:
            return None

    class _Backend:
        name = "kubernetes"

        def __init__(self):
            self.alive_map = {"sbx_1": True, "sbx_2": True, "sbx_3": True}

        def owns(self, handle: dict) -> bool:
            return True

        def handle_for(self, sbid: str) -> dict:
            return {"pod": sbid}

        async def create(self, sbid: str, template: str) -> dict:
            self.alive_map[sbid] = True
            return {"pod": sbid}

        async def write_workspace_mark(self, handle: dict, mark: str) -> None:
            return None

        async def alive(self, handle: dict) -> bool:
            alive_calls.append(handle["pod"])
            return self.alive_map.get(handle["pod"], False)

        async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
            return self.alive_map.get(handle["pod"], False)

        async def destroy(self, handle: dict) -> None:
            return None

        async def stop_processes(self, handle: dict) -> None:
            return None

    class _Store:
        def __init__(self):
            self.sess = {
                "session_id": "ses_1",
                "scope_key": "chat:sp1:e1",
                "space_id": "sp1",
                "epoch": 1,
                "thread_root_id": None,
                "root_task_id": "t1",
                "started_by": "ana",
                "background": False,
                "session_kind": "conversation",
                "owner_task_id": None,
                "last_task_id": "t1",
                "last_root_task_id": "t1",
                "template": "python",
                "state": "idle",
                "sandbox_id": "sbx_1",
                "label_ids": [1],
                "reset_marker": 0,
                "notice": "",
                "notice_seq": 0,
                "snapshot_uri": None,
                "snapshot_sha": None,
                "snapshot_files": 0,
                "snapshot_manifest": {},
                "has_jobs": False,
            }
            self.sbs = {
                "sbx_1": {
                    "sandbox_id": "sbx_1",
                    "status": "active",
                    "handle": {"pod": "sbx_1"},
                    "template": "python",
                    "backend": "kubernetes",
                    "unreachable_since": None,
                },
            }
            self.workers = {
                "sbx_1": {
                    "sandbox_id": "sbx_1",
                    "generation": 1,
                    "control_key": "aa" * 32,
                    "workspace_mark": "m1",
                },
            }
            self.next_box = 2
            self.valid_leases = {"lse_sbx_1"}

        @contextlib.asynccontextmanager
        async def one_connection(self):
            yield

        @contextlib.asynccontextmanager
        async def only_one(self):
            yield True

        async def find(self, scope_key: str):
            return dict(self.sess) if scope_key == self.sess["scope_key"] else None

        async def find_by_last_task(self, task_id: str):
            return dict(self.sess)

        async def session(self, sid: str):
            return dict(self.sess)

        async def sandbox(self, sbid: str):
            return dict(self.sbs[sbid]) if sbid in self.sbs else None

        async def worker(self, sbid: str):
            return dict(self.workers[sbid]) if sbid in self.workers else None

        async def set_worker(self, sbid: str, gen: int, key: str, *, workspace_mark: str = ""):
            self.workers[sbid] = {
                "sandbox_id": sbid,
                "generation": gen,
                "control_key": key,
                "workspace_mark": workspace_mark,
            }

        async def renew(self, lease_id: str, seconds: float) -> bool:
            renew_calls.append(lease_id)
            return lease_id in self.valid_leases

        async def take_with_context(self, sid, kind, task_id, tool, seconds):
            if self.sess["state"] not in ("ready", "busy", "idle"):
                return "moved", None, None, None, None
            sbid = self.sess["sandbox_id"]
            lid = f"lse_{sbid}"
            self.valid_leases.add(lid)
            return (
                "ok",
                {"lease_id": lid, "session_id": sid, "kind": kind},
                dict(self.sess),
                dict(self.sbs[sbid]),
                dict(self.workers[sbid]),
            )

        async def give_back(self, lease):
            return None

        async def begin_start(self, sid, holder, backend, limits, patience):
            sbid = f"sbx_{self.next_box}"
            self.next_box += 1
            box = {
                "sandbox_id": sbid,
                "status": "starting",
                "handle": {},
                "template": "python",
                "backend": backend,
                "unreachable_since": None,
            }
            self.sbs[sbid] = box
            self.sess.update(state="starting", sandbox_id=sbid)
            return "start", dict(box)

        async def created(self, sbid, handle, *, ready=False):
            self.sbs[sbid]["handle"] = handle
            self.sbs[sbid]["status"] = "ready" if ready else "active"
            return True

        async def started(self, sid, holder):
            self.sess["state"] = "ready"
            return True

        async def lose_sandbox(self, sid, notice, *, sandbox_id=None):
            if sandbox_id:
                self.valid_leases.discard(f"lse_{sandbox_id}")
            self.sess.update(
                state="stopped", sandbox_id=None, notice=notice, notice_seq=self.sess["notice_seq"] + 1
            )
            return True

        async def stopping(self, sbid):
            return True

        async def released(self, sbid):
            return None

        async def last_session_of(self, sbid):
            return None

        async def event(self, *a, **kw):
            return 1, None

        async def reported(self, *a, **kw):
            return None

        async def unrecorded(self, sid, root):
            return [], [], 0

        async def notice_seen(self, sid, root, seq):
            return None

        async def add_cell(self, *a, **kw):
            return None

        async def drop_dead_leases(self):
            return None

        async def all_live_workers(self):
            return []

        async def stuck_switches(self):
            return []

        async def half_closed(self):
            return []

        async def unreported(self, after=0):
            return []

        async def open_sessions(self):
            return []

        async def running_unleased(self):
            return []

        async def unused(self, limits):
            return []

        async def expired(self, limits):
            return []

        async def without_session(self):
            return []

        async def surplus_clean(self, limits):
            return []

        async def to_destroy(self, limits):
            return []

        async def claim_gc_blobs(self, grace):
            raise RuntimeError("corrupt URI in gc_blobs")

        async def gc_manifests(self, grace):
            return []

        async def reserve_clean(self, backend, tpl, limits):
            return None

    backend = _Backend()
    store = _Store()
    mgr = SessionManager(
        _Core(),
        backend,
        store,
        object(),
        limits=Limits(pool_size=0, health_cache_seconds=15.0, lease_seconds=3.0),
    )

    async def fake_start(*a, **kw):
        return None

    async def fake_ping(*a, **kw):
        return {"ok": True, "mark_ok": True}

    async def fake_save(*a, **kw):
        return SaveReport(state="saved")

    mgr.worker.start = fake_start
    mgr.worker.ping = fake_ping
    mgr.save_workspace = fake_save
    call = SimpleNamespace(claims=SimpleNamespace(task_id="t1", root_task="t1", space="sp1", epoch=1))

    mgr._note_healthy("sbx_1")
    backend.alive_map["sbx_1"] = False
    alive_calls.clear()
    async with mgr.use(call, "read_file") as held_rf:
        assert held_rf.health_cached is False
        assert held_rf.sandbox_id == "sbx_2"
        assert "sbx_1" in alive_calls

    mgr._note_healthy("sbx_2")
    run_attempts: list[str] = []

    async def _midstream_oserror(handle, key, gen, cell, code, timeout):
        run_attempts.append(handle["pod"])
        raise OSError("mid-stream socket drop")

    mgr.worker.run = _midstream_oserror
    async with mgr.use(call, "python", kind="run") as held_os:
        assert held_os.health_cached is True
        with pytest.raises(OSError, match="mid-stream socket drop"):
            await mgr.run_python(call, held_os, "c_os", "cell-os", "x=1", 30)
    assert run_attempts == ["sbx_2"]

    mgr._note_healthy("sbx_2")
    backend.alive_map["sbx_2"] = False
    run_attempts.clear()

    async def _handshake_then_cut(handle, key, gen, cell, code, timeout):
        pod = handle["pod"]
        run_attempts.append(pod)
        if pod == "sbx_2":
            raise ExecHandshakeError("pod evicted before websocket upgrade")
        raise WorkerCut("run")

    async def _fake_after_cut(handle, w, cell):
        after_cut_calls.append((handle["pod"], cell))
        return {
            "ok": True,
            "exit_code": 0,
            "stdout": "recovered via after_cut",
            "stderr": "",
            "result": "ok",
            "names": [],
            "cells": 1,
            "seconds": 0.01,
        }

    mgr.worker.run = _handshake_then_cut
    mgr._after_cut = _fake_after_cut
    async with mgr.use(call, "python", kind="run") as held_cut:
        assert held_cut.health_cached is True
        res_cut = await mgr.run_python(call, held_cut, "c_cut", "cell-cut", "x=2", 30)
        assert res_cut["stdout"] == "recovered via after_cut"
        assert held_cut.sandbox_id == "sbx_3"
    assert run_attempts == ["sbx_2", "sbx_3"]
    assert after_cut_calls == [("sbx_3", "c_cut")]

    held_ren = SessionLease(
        session=dict(store.sess),
        sandbox={"sandbox_id": "sbx_old", "handle": {"pod": "sbx_old"}},
        scope={},
        lease={"lease_id": "lse_old"},
        worker={"control_key": "aa" * 32, "generation": 1},
    )
    store.valid_leases = {"lse_new"}
    renew_calls.clear()

    async def _swap_on_old_renew(lease_id: str, seconds: float) -> bool:
        renew_calls.append(lease_id)
        if lease_id == "lse_old":
            held_ren.lease = {"lease_id": "lse_new"}
            held_ren.sandbox = {"sandbox_id": "sbx_3", "handle": {"pod": "sbx_3"}}
            return False
        return True

    store.renew = _swap_on_old_renew
    orig_sleep = asyncio.sleep
    mgr.limits = Limits(pool_size=0, lease_seconds=3.0, supervisor_quiet_seconds=10.0)
    renew_calls.clear()
    held_ren.lease = {"lease_id": "lse_old"}
    held_ren.sandbox = {"sandbox_id": "sbx_old", "handle": {"pod": "sbx_old"}}
    ticks = 0

    async def _fast_sleep(_delay: float) -> None:
        nonlocal ticks
        ticks += 1
        if ticks > 4:
            raise asyncio.CancelledError
        await orig_sleep(0)

    orig_sessions_sleep = asyncio.sleep
    asyncio.sleep = _fast_sleep
    try:
        with pytest.raises(asyncio.CancelledError):
            await mgr._renew_loop(held_ren)
    finally:
        asyncio.sleep = orig_sessions_sleep
    assert "lse_old" in renew_calls and "lse_new" in renew_calls

    refill_called = False

    async def _track_refill():
        nonlocal refill_called
        refill_called = True
        return [], []

    mgr._refill_warm_pool = _track_refill
    up = await mgr.upkeep_once()
    assert refill_called is True
    assert any("gc_blobs:" in e for e in up["errors"])


async def test_seed_copy_cancels_sibling_tasks_before_releasing_parent_hold():
    from sandbox_mcp.config import Limits
    from sandbox_mcp.sessions.manager import SessionManager
    from sandbox_mcp.sessions.models import SessionLease
    from sandbox_mcp.snapshots.digests import SnapshotMissing

    hold_released = False
    sibling_cancelled = False
    sibling_started = asyncio.Event()

    class _Core:
        async def check_sandbox_scopes(self, refs):
            return [{"alive": True, "running": True, "reset_marker": 0}]

        async def sandbox_scope(self, task_id, label_ids):
            return {"allowed": True}

    class _Store:
        async def save_info(self, sid):
            return SimpleNamespace(
                save_seq=1,
                snapshot_manifest={
                    "a.txt": {"sha256": "a" * 64, "bytes": 10, "mtime_ns": 1, "uri": "file:///snaps/a"},
                    "b.txt": {"sha256": "b" * 64, "bytes": 10, "mtime_ns": 1, "uri": "file:///snaps/b"},
                },
            )

        async def session(self, sid):
            return {
                "session_id": sid,
                "state": "idle",
                "space_id": "sp1",
                "epoch": 1,
                "label_ids": [1],
                "reset_marker": 0,
            }

        async def copy_inputs(self, src, dst):
            return None

        async def register_blobs(self, sid, blobs):
            return None

    class _Snaps:
        def blob_place(self, space, epoch, sid, sha, *, nonce=None):
            return f"file:///snaps/{sid}/{sha}-{nonce}"

        async def copy(self, src, dst, space, sha, expected_bytes=None):
            nonlocal sibling_cancelled
            if sha.startswith("a"):
                await sibling_started.wait()
                raise SnapshotMissing(src)
            sibling_started.set()
            try:
                await asyncio.sleep(10.0)
            except asyncio.CancelledError:
                assert hold_released is False, "sibling copy must be cancelled BEFORE parent hold releases!"
                sibling_cancelled = True
                raise
            return 10

    mgr = SessionManager(_Core(), object(), _Store(), _Snaps(), limits=Limits(pool_size=0))

    @contextlib.asynccontextmanager
    async def _fake_hold(*_a, **_kw):
        nonlocal hold_released
        try:
            yield object()
        finally:
            hold_released = True

    async def _fake_taint(*_a, **_kw):
        return [1]

    mgr._hold_saved = _fake_hold
    mgr.taint = _fake_taint

    call = SimpleNamespace(claims=SimpleNamespace(task_id="t2", root_task="t1", space="sp1", epoch=1))
    held = SessionLease(
        session={"session_id": "ses_child", "space_id": "sp1", "epoch": 1, "state": "idle", "label_ids": []},
        sandbox={"sandbox_id": "sbx_c", "handle": {}},
        scope={},
        lease={"lease_id": "lse_c"},
    )
    parent = {
        "session_id": "ses_parent",
        "space_id": "sp1",
        "epoch": 1,
        "reset_marker": 0,
        "session_kind": "conversation",
        "root_task_id": "t1",
    }
    with pytest.raises(FileNotFoundError, match="a.txt is no longer in storage"):
        await mgr._copy_saved(call, held, parent, ["a.txt", "b.txt"], "seed_from_parent", "your lead")
    assert sibling_cancelled is True
    assert hold_released is True
