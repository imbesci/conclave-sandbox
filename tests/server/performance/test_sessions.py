from __future__ import annotations

import contextlib
from types import SimpleNamespace


async def test_sessions_scope_dedup_health_cache_recovery_and_upkeep_dedup():
    from sandbox_mcp.config import Limits
    from sandbox_mcp.sessions.manager import SessionManager
    from sandbox_mcp.store.models import LiveWorker
    from sandbox_mcp.worker import WorkerGone

    scope_calls: list[tuple[str, list[int]]] = []
    alive_calls: list[str] = []
    ping_calls: list[str] = []
    run_calls: list[str] = []

    class FakeCore:
        async def sandbox_scope(self, task_id: str, label_ids: list[int]) -> dict:
            scope_calls.append((task_id, list(label_ids)))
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

    class FakeBackend:
        name = "kubernetes"

        def __init__(self):
            self.alive_map = {"sbx_1": True, "sbx_2": True}
            self.destroyed: list[str] = []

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
            pod = handle["pod"]
            alive_calls.append(pod)
            return self.alive_map.get(pod, False)

        async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
            return self.alive_map.get(handle["pod"], False)

        async def destroy(self, handle: dict) -> None:
            self.destroyed.append(handle["pod"])

        async def stop_processes(self, handle: dict) -> None:
            return None

    class FakeStore:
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
                "label_ids": [10, 20],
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
                }
            }
            self.workers = {
                "sbx_1": {
                    "sandbox_id": "sbx_1",
                    "generation": 1,
                    "control_key": "aa" * 32,
                    "workspace_mark": "m1",
                }
            }
            self.next_box = 2
            self.clear_unreachable_calls = 0

        @contextlib.asynccontextmanager
        async def one_connection(self):
            yield

        @contextlib.asynccontextmanager
        async def only_one(self):
            yield True

        async def find(self, scope_key: str):
            return dict(self.sess) if scope_key == self.sess["scope_key"] else None

        async def find_by_last_task(self, task_id: str):
            return dict(self.sess) if task_id == self.sess["last_task_id"] else None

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

        async def clear_unreachable(self, sbid: str):
            self.clear_unreachable_calls += 1

        async def take_with_context(self, sid, kind, task_id, tool, seconds):
            if self.sess["state"] not in ("ready", "busy", "idle"):
                return "moved", None, None, None, None
            sbid = self.sess["sandbox_id"]
            lease = {"lease_id": f"lse_{sbid}", "session_id": sid, "kind": kind}
            return "ok", lease, dict(self.sess), dict(self.sbs[sbid]), dict(self.workers[sbid])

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
            sbid = self.sess["sandbox_id"]
            if not sbid:
                return []
            w = self.workers[sbid]
            return [
                LiveWorker(
                    sandbox_id=sbid,
                    status="active",
                    handle=self.sbs[sbid]["handle"],
                    workspace_mark=w["workspace_mark"],
                    generation=w["generation"],
                    control_key=w["control_key"],
                    session_id="ses_1",
                    snapshot_uri=None,
                    snapshot_sha=None,
                    snapshot_files=0,
                    unreachable_since=None,
                )
            ]

        async def stuck_switches(self):
            return []

        async def half_closed(self):
            return []

        async def unreported(self, after=0):
            return []

        async def open_sessions(self):
            return [dict(self.sess)]

        async def running_unleased(self):
            sbid = self.sess["sandbox_id"]
            return [
                {
                    **self.sess,
                    "handle": self.sbs[sbid]["handle"],
                    "workspace_mark": self.workers[sbid]["workspace_mark"],
                }
            ]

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
            return []

        async def gc_manifests(self, grace):
            return []

        async def reserve_clean(self, backend, tpl, limits):
            return None

        async def close(self):
            return None

    backend = FakeBackend()
    store = FakeStore()
    mgr = SessionManager(
        FakeCore(),
        backend,
        store,
        object(),
        limits=Limits(pool_size=0, health_cache_seconds=15.0),
    )

    async def fake_start(handle, key, gen, *, max_quiet=None, ws_mark=""):
        return None

    async def fake_ping(handle, key, gen, *, wait=15):
        ping_calls.append(handle["pod"])
        return {"ok": True, "mark_ok": True}

    async def fake_run(handle, key, gen, cell, code, timeout):
        pod = handle["pod"]
        run_calls.append(pod)
        if not backend.alive_map.get(pod, False):
            raise WorkerGone("pod evicted")
        return {
            "ok": True,
            "exit_code": 0,
            "stdout": f"ran on {pod}",
            "stderr": "",
            "result": pod,
            "names": [],
            "cells": 1,
            "seconds": 0.01,
        }

    mgr.worker.start = fake_start
    mgr.worker.ping = fake_ping
    mgr.worker.run = fake_run

    async def fake_save(held_or_sess, **kw):
        from sandbox_mcp.sessions.models import SaveReport

        return SaveReport(state="saved", manifest_paths=("a.csv",))

    mgr.save_workspace = fake_save

    call = SimpleNamespace(claims=SimpleNamespace(task_id="t1", root_task="t1", space="sp1", epoch=1))

    async with mgr.use(call, "python", kind="run") as held1:
        assert len(scope_calls) == 1 and scope_calls[0] == ("t1", [10, 20])
        assert held1.health_cached is False
        assert alive_calls == ["sbx_1"] and ping_calls == ["sbx_1"]
        assert store.clear_unreachable_calls == 0

    alive_calls.clear()
    ping_calls.clear()
    scope_calls.clear()
    async with mgr.use(call, "python", kind="run") as held2:
        assert len(scope_calls) == 1 and scope_calls[0] == ("t1", [10, 20])
        assert held2.health_cached is True
        assert alive_calls == [] and ping_calls == []
        res = await mgr.run_python(call, held2, "c1", "cell-1", "1+1", 30)
        assert res["result"] == "sbx_1"

    backend.alive_map["sbx_1"] = False
    alive_calls.clear()
    ping_calls.clear()
    run_calls.clear()
    async with mgr.use(call, "python", kind="run") as held3:
        assert held3.health_cached is True
        res = await mgr.run_python(call, held3, "c2", "cell-2", "2+2", 30)
        assert res["result"] == "sbx_2"
        assert held3.sandbox_id == "sbx_2"
        assert "sbx_1" in backend.destroyed
        assert run_calls == ["sbx_1", "sbx_2"]

    alive_calls.clear()
    ping_calls.clear()
    up = await mgr.upkeep_once()
    assert up["errors"] == []
    assert alive_calls == ["sbx_2"], f"expected 1 alive check per upkeep tick, got {alive_calls}"
    assert ping_calls == ["sbx_2"], f"expected 1 ping check per upkeep tick, got {ping_calls}"
    assert store.clear_unreachable_calls == 0
