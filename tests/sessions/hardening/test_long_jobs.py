from __future__ import annotations

import asyncio
import hashlib
import os
import shlex
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path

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
    _free_port,
    _fresh_db,
    cleanup_sandbox_root,
    cleanup_temp_dir,
    register_sandbox_root,
    register_temp_dir,
)
from tests.sessions.hardening.helpers import (
    _artifact,
    _call,
    _ContainerSemanticsBackend,
    _new_room,
    _new_task,
    _payload,
    _pid_alive,
    _spawn_sandbox_server,
    _text,
)


@pytest.mark.parametrize("container_semantics", [False, True])
async def test_supervisor_quiet_timeout_does_not_kill_active_long_exec(
    core, stack, world, container_semantics: bool
):
    """A legitimate `exec` command running longer than `supervisor_quiet_seconds` must never be killed by the
    supervisor quiet watchdog, on either local (`cleanup_dir`) or container (`cleanup_work=True`) backends."""
    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from conclave_mcp_kit.server import http_app as kit_http_app

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sbx_lexec_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-lexec-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-lexec-snap-"))
    backend = _ContainerSemanticsBackend(root) if container_semantics else LocalBackend(root)
    snaps = SnapshotStore(f"file://{snap_dir}")
    snaps.base = f"file://{snap_dir}/sandbox-snapshots"
    limits = Limits().with_(supervisor_quiet_seconds=1.2, upkeep_seconds=0.3, pool_size=0)
    srv = create(
        core=CoreClient("sandbox"),
        backend=backend,
        store=SandboxStore(state_url),
        artifacts=ArtifactStore(),
        snapshots=snaps,
        limits=limits,
    )
    served = Served(kit_http_app(srv), f"sandbox-lexec-{tag}")
    try:
        s, b, sb = stack["session"].url, stack["broker"].url, served.url
        room = _new_room(core, s, name=f"Long Exec {tag}")
        t1 = _new_task(core, s, room)
        expected_bytes = b"IMPORTANT_DATA_" + os.urandom(256)
        r_init = await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": f"open('saved.bin', 'wb').write({expected_bytes!r})\n'ok'"},
        )
        assert not r_init.is_error, _text(r_init)
        box_id = _payload(r_init)["sandbox_id"]

        stop_upkeep = asyncio.Event()

        async def _upkeep() -> None:
            while not stop_upkeep.is_set():
                await srv._sessions.upkeep_once()
                await asyncio.sleep(0.25)

        upkeep_task = asyncio.create_task(_upkeep())
        try:
            r_exec = await _call(
                core,
                b,
                sb,
                t1,
                "exec",
                {
                    "command": f"sleep 2.4 && {shlex.quote(sys.executable)} -c \"import hashlib; print(hashlib.sha256(open('saved.bin','rb').read()).hexdigest())\"",
                    "timeout": 15,
                },
            )
        finally:
            stop_upkeep.set()
            await upkeep_task

        assert not r_exec.is_error, _text(r_exec)
        body = _payload(r_exec)
        assert body["exit_code"] == 0, f"active exec was killed mid-run: {body}"
        assert body["sandbox_id"] == box_id
        assert hashlib.sha256(expected_bytes).hexdigest() in body["stdout"]
        assert (Path(root) / box_id / "work" / "saved.bin").read_bytes() == expected_bytes
    finally:
        served.stop()
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


async def test_heartbeat_keeps_all_sandboxes_alive_when_upkeep_is_stuck_and_during_office_upload_restore(
    core, stack, world, monkeypatch
):
    """While the server lives, an independent heartbeat loop (and per-call lease/restore pingers) keeps EVERY
    sandbox alive past supervisor_quiet_seconds even when upkeep_once() is completely stuck: idle sessions,
    busy long exec, warm pool, Office work, slow uploads, and slow restores."""
    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from sandbox_mcp.server import http_app as sandbox_http_app

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sbx_hb_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-hb-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-hb-snap-"))
    backend = LocalBackend(root)
    snaps = SnapshotStore(f"file://{snap_dir}")
    snaps.base = f"file://{snap_dir}/sandbox-snapshots"
    limits = Limits().with_(supervisor_quiet_seconds=1.2, upkeep_seconds=0.3, pool_size=1)
    srv = create(
        core=CoreClient("sandbox"),
        backend=backend,
        store=SandboxStore(state_url),
        artifacts=ArtifactStore(),
        snapshots=snaps,
        limits=limits,
    )
    served = Served(sandbox_http_app(srv), f"sandbox-hb-{tag}")
    try:
        s, b, sb = stack["session"].url, stack["broker"].url, served.url
        mgr = srv._sessions

        deadline = time.monotonic() + 10.0
        warm_id = ""
        while time.monotonic() < deadline:
            warm = await mgr.store.warm_workers()
            if warm:
                warm_id = warm[0].sandbox_id
                break
            await asyncio.sleep(0.15)
        assert warm_id, "warm pool did not populate"
        warm_pid = int((Path(root) / warm_id / "ctl" / "pid").read_text().strip())

        room_idle = _new_room(core, s, name=f"Idle HB {tag}")
        t_idle = _new_task(core, s, room_idle)
        r_idle = _payload(
            await _call(
                core,
                b,
                sb,
                t_idle,
                "python",
                {"code": "idle_var = 4242\nopen('idle.txt','w').write('keep-idle')\nidle_var"},
            )
        )
        idle_box = r_idle["sandbox_id"]
        idle_sup = int((Path(root) / idle_box / "ctl" / "pid").read_text().strip())

        room_work = _new_room(core, s, name=f"Work HB {tag}")
        t_work = _new_task(core, s, room_work)
        r_w0 = _payload(
            await _call(
                core,
                b,
                sb,
                t_work,
                "python",
                {"code": "work_var = 99\nopen('base.txt','w').write('base-data')\nwork_var"},
            )
        )
        work_box = r_w0["sandbox_id"]

        deadline = time.monotonic() + 10.0
        warm_id = ""
        while time.monotonic() < deadline:
            warm = await mgr.store.warm_workers()
            if warm:
                warm_id = warm[0].sandbox_id
                break
            await asyncio.sleep(0.15)
        assert warm_id
        warm_pid = int((Path(root) / warm_id / "ctl" / "pid").read_text().strip())

        orig_upkeep = mgr.upkeep_once
        unblock_upkeep = asyncio.Event()

        async def _stuck_upkeep():
            async with mgr.store.only_one():
                await unblock_upkeep.wait()
            return {"skipped": True}

        monkeypatch.setattr(mgr, "upkeep_once", _stuck_upkeep)
        try:
            r_exec = await _call(
                core, b, sb, t_work, "exec", {"command": "sleep 2.6 && cat base.txt", "timeout": 15}
            )
            assert not r_exec.is_error, _text(r_exec)
            p_exec = _payload(r_exec)
            assert p_exec["exit_code"] == 0 and p_exec["stdout"].strip() == "base-data"
            assert p_exec["sandbox_id"] == work_box

            assert _pid_alive(idle_sup), "idle supervisor died while upkeep was stuck"
            assert _pid_alive(warm_pid), "warm-pool supervisor died while upkeep was stuck"
            r_idle2 = _payload(await _call(core, b, sb, t_idle, "python", {"code": "idle_var + 1"}))
            assert r_idle2["result"] == "4243" and r_idle2["sandbox_id"] == idle_box

            from sandbox_mcp.tools import deliverables, editing, inspecting, office_run, slide_packs

            orig_office = slide_packs.run_office_in_executor

            async def _slow_office(*args, **kwargs):
                await asyncio.sleep(1.8)
                return await orig_office(*args, **kwargs)

            monkeypatch.setattr(office_run, "run_office_in_executor", _slow_office)
            monkeypatch.setattr(deliverables, "run_office_in_executor", _slow_office)
            monkeypatch.setattr(editing, "run_office_in_executor", _slow_office)
            monkeypatch.setattr(inspecting, "run_office_in_executor", _slow_office)
            monkeypatch.setattr(slide_packs, "run_office_in_executor", _slow_office)
            r_off = await _call(
                core,
                b,
                sb,
                t_work,
                "office_create",
                {
                    "format": "xlsx",
                    "path": "slow_model.xlsx",
                    "title": "Slow Model",
                    "export_artifact": False,
                    "tables": [{"name": "Data", "columns": ["K", "V"], "rows": [["Rev", 123]]}],
                },
            )
            monkeypatch.setattr(office_run, "run_office_in_executor", orig_office)
            monkeypatch.setattr(deliverables, "run_office_in_executor", orig_office)
            monkeypatch.setattr(editing, "run_office_in_executor", orig_office)
            monkeypatch.setattr(inspecting, "run_office_in_executor", orig_office)
            monkeypatch.setattr(slide_packs, "run_office_in_executor", orig_office)
            assert not r_off.is_error, _text(r_off)
            assert _payload(r_off)["sandbox_id"] == work_box

            art_bytes = b"col1,col2\nalpha,100\nbeta,200\n"
            art_id = await _artifact(core, s, room_work, 1, [world["credit"]], "slow_up.csv", art_bytes)
            orig_put = backend.put_file

            async def _slow_put(handle, path, data):
                await asyncio.sleep(1.8)
                return await orig_put(handle, path, data)

            monkeypatch.setattr(backend, "put_file", _slow_put)
            r_up = await _call(
                core, b, sb, t_work, "load_data", {"artifact_id": art_id, "path": "data/slow_up.csv"}
            )
            monkeypatch.setattr(backend, "put_file", orig_put)
            assert not r_up.is_error, _text(r_up)
            assert _payload(r_up)["sandbox_id"] == work_box
            assert (Path(root) / work_box / "work" / "data" / "slow_up.csv").read_bytes() == art_bytes

            model_bytes = (Path(root) / work_box / "work" / "slow_model.xlsx").read_bytes()
            await backend.destroy(backend.handle_for(work_box))
            orig_restore = backend.restore_work_file

            async def _slow_restore(*args, **kwargs):
                await asyncio.sleep(0.8)
                return await orig_restore(*args, **kwargs)

            monkeypatch.setattr(backend, "restore_work_file", _slow_restore)
            r_restored = await _call(core, b, sb, t_work, "read_file", {"path": "data/slow_up.csv"})
            monkeypatch.setattr(backend, "restore_work_file", orig_restore)
            assert not r_restored.is_error, _text(r_restored)
            p_res = _payload(r_restored)
            new_box = p_res["sandbox_id"]
            assert new_box != work_box
            assert p_res["content"].encode() == art_bytes
            assert (Path(root) / new_box / "work" / "slow_model.xlsx").read_bytes() == model_bytes
            r_py_after = _payload(
                await _call(core, b, sb, t_work, "python", {"code": "open('base.txt').read()"})
            )
            assert r_py_after["result"] == "base-data" and r_py_after["sandbox_id"] == new_box
        finally:
            unblock_upkeep.set()
            monkeypatch.setattr(mgr, "upkeep_once", orig_upkeep)
    finally:
        served.stop()
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


@pytest.mark.parametrize("container_semantics", [False, True])
async def test_background_job_survives_multiple_upkeep_rounds_past_quiet_limit(
    core, stack, world, container_semantics: bool
):
    """A real background job running across several upkeep rounds (> 2.5x supervisor_quiet_seconds) on a real
    server subprocess stays alive on both local and container (`cleanup_work=True`) backends, saves completed
    stages incrementally, and commits exact final bytes."""
    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sbx_bgq_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-bgq-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-bgq-snap-"))
    port = _free_port()
    proc: subprocess.Popen | None = None
    try:
        proc = _spawn_sandbox_server(
            port=port,
            state_url=state_url,
            root=root,
            snap_dir=snap_dir,
            quiet_seconds=1.2,
            upkeep_seconds=0.35,
            container_semantics=container_semantics,
        )
        sb = f"http://127.0.0.1:{port}"
        s, b = stack["session"].url, stack["broker"].url
        room = _new_room(core, s, name=f"BG Quiet Room {tag}")
        t1 = _new_task(core, s, room)

        init = _payload(
            await _call(
                core, b, sb, t1, "python", {"code": "seed = 55\nopen('seed.txt','w').write('seed-ok')\nseed"}
            )
        )
        box_id = init["sandbox_id"]
        sup_pid = int((Path(root) / box_id / "ctl" / "pid").read_text().strip())

        bg_script = (
            f'{shlex.quote(sys.executable)} -c "'
            "import time; "
            "open('stage1.txt', 'w').write('STAGE_1_COMPLETE\\n'); "
            "time.sleep(1.5); "
            "open('stage2.txt', 'w').write('STAGE_2_COMPLETE\\n'); "
            "time.sleep(1.5); "
            "open('final.bin', 'wb').write(bytes(range(256)) * 16)\""
        )
        r_bg = _payload(await _call(core, b, sb, t1, "exec", {"command": bg_script, "background": True}))
        job_id = r_bg["job_id"]

        await asyncio.sleep(3.3)
        assert _pid_alive(sup_pid), "supervisor died while background job was running across upkeep rounds"

        st = _payload(await _call(core, b, sb, t1, "job_status", {"job_id": job_id}))
        for _ in range(20):
            if st["state"] == "done":
                break
            await asyncio.sleep(0.2)
            st = _payload(await _call(core, b, sb, t1, "job_status", {"job_id": job_id}))
        assert st["state"] == "done" and st["exit_code"] == 0 and st["sandbox_id"] == box_id

        check = _payload(await _call(core, b, sb, t1, "python", {"code": "seed + 1"}))
        assert check["result"] == "56" and check["sandbox_id"] == box_id
        assert (Path(root) / box_id / "work" / "stage1.txt").read_bytes() == b"STAGE_1_COMPLETE\n"
        assert (Path(root) / box_id / "work" / "stage2.txt").read_bytes() == b"STAGE_2_COMPLETE\n"
        assert (Path(root) / box_id / "work" / "final.bin").read_bytes() == bytes(range(256)) * 16

        sess_row = await SandboxStore(state_url).session(init["session_id"])
        assert sess_row is not None
        assert set((sess_row["snapshot_manifest"] or {}).keys()) == {
            "seed.txt",
            "stage1.txt",
            "stage2.txt",
            "final.bin",
        }
        await _call(core, b, sb, t1, "reset")
    finally:
        if proc is not None and proc.poll() is None:
            proc.kill()
            proc.wait(timeout=5)
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")
