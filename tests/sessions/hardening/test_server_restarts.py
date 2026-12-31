from __future__ import annotations

import asyncio
import os
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path
from urllib.parse import urlparse

import psycopg
from conclave_mcp_kit import CoreClient
from sandbox_mcp.config import Limits
from sandbox_mcp.snapshots.store import SnapshotStore
from sandbox_mcp.store.store import SandboxStore

from tests.conftest import (
    BASE,
    _free_port,
    _fresh_db,
    cleanup_sandbox_root,
    cleanup_temp_dir,
    register_sandbox_root,
    register_temp_dir,
)
from tests.sessions.hardening.helpers import (
    _call,
    _new_room,
    _new_task,
    _payload,
    _pid_alive,
    _spawn_sandbox_server,
    _text,
)


async def test_orphaned_supervisor_exits_and_removes_folder_after_hard_server_kill(core, stack, world):
    """Kill sandbox-mcp with SIGKILL: after supervisor_quiet_seconds without contact, supervisor + runner exit
    and the local sandbox folder is removed (while upkeep pings keep it alive as long as the server lives)."""
    import signal

    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from sandbox_mcp.py_worker.processes import _children

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sandbox_kill_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-kill-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-kill-snap-"))
    port = _free_port()
    proc: subprocess.Popen | None = None
    try:
        proc = _spawn_sandbox_server(
            port=port,
            state_url=state_url,
            root=root,
            snap_dir=snap_dir,
            quiet_seconds=2.0,
            upkeep_seconds=0.5,
        )
        sb_url = f"http://127.0.0.1:{port}"
        s, b = stack["session"].url, stack["broker"].url
        room = _new_room(core, s, name=f"Kill Room {tag}")
        t1 = _new_task(core, s, room)

        res = _payload(
            await _call(
                core,
                b,
                sb_url,
                t1,
                "python",
                {"code": "secret_val = 777\nopen('durable.txt', 'w').write('ok')\nsecret_val"},
            )
        )
        assert res["result"] == "777"
        box_id = res["sandbox_id"]
        box_dir = Path(root) / box_id
        sup_pid = int((box_dir / "ctl" / "pid").read_text().strip())
        kids = _children(sup_pid)
        assert kids, "expected live runner child under supervisor"
        runner_pid = kids[0]
        assert _pid_alive(sup_pid) and _pid_alive(runner_pid)

        await asyncio.sleep(2.8)
        assert _pid_alive(sup_pid) and _pid_alive(runner_pid) and box_dir.is_dir()
        still = _payload(await _call(core, b, sb_url, t1, "python", {"code": "secret_val + 1"}))
        assert still["result"] == "778" and still["sandbox_id"] == box_id

        os.kill(proc.pid, signal.SIGKILL)
        proc.wait(timeout=5)
        proc = None

        deadline = time.monotonic() + 6.0
        while time.monotonic() < deadline:
            if not _pid_alive(sup_pid) and not _pid_alive(runner_pid) and not box_dir.exists():
                break
            await asyncio.sleep(0.15)
        assert not _pid_alive(sup_pid), f"orphaned supervisor {sup_pid} stayed alive after hard server kill"
        assert not _pid_alive(runner_pid), f"orphaned runner {runner_pid} stayed alive after hard server kill"
        assert not box_dir.exists(), f"orphaned sandbox folder {box_dir} was not removed"
    finally:
        if proc is not None and proc.poll() is None:
            proc.kill()
            proc.wait(timeout=5)
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


async def test_server_restart_within_quiet_limit_keeps_python_session_and_sweeps_leftovers(
    core, stack, world
):
    """A normal server restart within supervisor_quiet_seconds preserves the live Python session and its
    in-memory variables, while startup leftover sweep cleans up untracked orphan sandbox folders."""
    import signal

    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sandbox_rst_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-rst-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-rst-snap-"))
    port1 = _free_port()
    port2 = _free_port()
    proc1: subprocess.Popen | None = None
    proc2: subprocess.Popen | None = None
    try:
        proc1 = _spawn_sandbox_server(
            port=port1,
            state_url=state_url,
            root=root,
            snap_dir=snap_dir,
            quiet_seconds=20.0,
            upkeep_seconds=0.5,
        )
        s, b = stack["session"].url, stack["broker"].url
        room = _new_room(core, s, name=f"Restart Room {tag}")
        t1 = _new_task(core, s, room)

        res1 = _payload(
            await _call(
                core,
                b,
                f"http://127.0.0.1:{port1}",
                t1,
                "python",
                {
                    "code": "kept_across_restart = 999\nopen('keep.txt', 'w').write('survived')\nkept_across_restart"
                },
            )
        )
        assert res1["result"] == "999"
        box_id = res1["sandbox_id"]
        box_dir = Path(root) / box_id
        sup_pid = int((box_dir / "ctl" / "pid").read_text().strip())

        orphan_dir = Path(root) / "sbx_orphan_leftover"
        (orphan_dir / "work").mkdir(parents=True)
        (orphan_dir / "work" / "stale.txt").write_text("leftover")

        os.kill(proc1.pid, signal.SIGKILL)
        proc1.wait(timeout=5)
        proc1 = None

        proc2 = _spawn_sandbox_server(
            port=port2,
            state_url=state_url,
            root=root,
            snap_dir=snap_dir,
            quiet_seconds=20.0,
            upkeep_seconds=0.5,
        )

        deadline = time.monotonic() + 5.0
        while time.monotonic() < deadline and orphan_dir.exists():
            await asyncio.sleep(0.1)
        assert not orphan_dir.exists(), "startup leftover sweep did not remove orphan folder"
        assert box_dir.is_dir() and _pid_alive(sup_pid)

        res2 = _payload(
            await _call(
                core,
                b,
                f"http://127.0.0.1:{port2}",
                t1,
                "python",
                {"code": "kept_across_restart + 1"},
            )
        )
        assert res2["result"] == "1000"
        assert res2["sandbox_id"] == box_id
        assert int((box_dir / "ctl" / "pid").read_text().strip()) == sup_pid
        rd = _payload(
            await _call(core, b, f"http://127.0.0.1:{port2}", t1, "read_file", {"path": "keep.txt"})
        )
        assert rd["content"] == "survived"

        await _call(core, b, f"http://127.0.0.1:{port2}", t1, "reset")
    finally:
        for p in (proc1, proc2):
            if p is not None and p.poll() is None:
                p.kill()
                p.wait(timeout=5)
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


async def test_background_job_open_write_is_not_committed_by_concurrent_tool(
    core, stack, world, isolated_env
):
    """SaveInfo must include has_jobs (typed record) so an unrelated write_file during a background job
    keeps check_open_write enabled and never overwrites a clean committed file with partial bytes."""
    from sandbox_mcp.store.models import SaveInfo

    limits = Limits().with_(save_settle_seconds=0.5, pool_size=0)
    served, sessions, _backend, _snaps, _url = isolated_env(limits=limits)
    s, b, sb = stack["session"].url, stack["broker"].url, served.url

    room = _new_room(core, s, name="Bg Open Write Room")
    t1 = _new_task(core, s, room)

    r0 = await _call(core, b, sb, t1, "write_file", {"path": "report.csv", "content": "CLEAN_COMPLETE_V1\n"})
    assert not r0.is_error, _text(r0)
    session_id = _payload(r0)["session_id"]

    info0 = await sessions.store.save_info(session_id)
    assert isinstance(info0, SaveInfo) and info0.has_jobs is False
    v1_sha = info0.snapshot_manifest["report.csv"]["sha256"]

    bg_cmd = (
        f'{sys.executable} -c "'
        "import time; f = open('report.csv', 'w'); "
        "f.write('HALF_WRITTEN_CORRUPT'); f.flush(); "
        "open('ready.flag', 'w').write('1'); "
        "time.sleep(5); f.write('_END\\n'); f.close()\""
    )
    r_bg = await _call(core, b, sb, t1, "exec", {"command": bg_cmd, "background": True})
    assert not r_bg.is_error, _text(r_bg)

    for _ in range(40):
        lst = _payload(await _call(core, b, sb, t1, "list_files", {}))["files"]
        if any(f["path"] == "ready.flag" for f in lst):
            break
        await asyncio.sleep(0.1)
    await asyncio.sleep(0.7)

    info_mid = await sessions.store.save_info(session_id)
    assert isinstance(info_mid, SaveInfo) and info_mid.has_jobs is True

    r_other = await _call(core, b, sb, t1, "write_file", {"path": "notes.txt", "content": "unrelated note\n"})
    assert not r_other.is_error, _text(r_other)

    info_after = await sessions.store.save_info(session_id)
    assert info_after is not None
    assert info_after.snapshot_manifest["report.csv"]["sha256"] == v1_sha
    assert "notes.txt" in info_after.snapshot_manifest


async def test_close_session_keeps_failed_delete_records_retries_after_restart_and_prioritizes_revoked(
    core, stack, world, isolated_env, monkeypatch
):
    """On transient storage delete failure, _finalize_closed keeps failed URI records intact, calls retire(),
    leaves the session 'closing', retries cleanly after a server restart, and drains 'revoked' sessions first."""
    from sandbox_mcp.sessions.manager import SessionManager

    limits = Limits().with_(pool_size=0)
    served, sessions, backend, snaps, state_url = isolated_env(limits=limits)
    s, b, sb = stack["session"].url, stack["broker"].url, served.url

    room_reset = _new_room(core, s, name="Reset Delete Fail Room")
    room_revoked = _new_room(core, s, name="Revoke Delete Fail Room")
    t_reset = _new_task(core, s, room_reset)
    t_revoked = _new_task(core, s, room_revoked)

    r_reset = _payload(
        await _call(core, b, sb, t_reset, "write_file", {"path": "ordinary.txt", "content": "ORDINARY\n"})
    )
    r_revoked = _payload(
        await _call(
            core, b, sb, t_revoked, "write_file", {"path": "confidential.txt", "content": "TOP_SECRET_DATA\n"}
        )
    )
    sid_reset, sid_revoked = r_reset["session_id"], r_revoked["session_id"]

    tracked_reset = await sessions.store.session_objects(sid_reset)
    tracked_revoked = await sessions.store.session_objects(sid_revoked)
    assert len(tracked_reset) >= 2 and len(tracked_revoked) >= 2

    orig_delete = snaps.delete
    retired: list[str] = []

    async def _fail_delete(uri: str) -> None:
        raise RuntimeError("transient S3 503 during DeleteObject")

    async def _record_retire(uri: str) -> None:
        retired.append(uri)

    monkeypatch.setattr(snaps, "delete", _fail_delete)
    monkeypatch.setattr(snaps, "retire", _record_retire)

    await sessions.close_session(sid_reset, "reset")
    await sessions.close_session(sid_revoked, "revoked")

    for sid, expected_uris in ((sid_reset, tracked_reset), (sid_revoked, tracked_revoked)):
        row = await sessions.store.session(sid)
        remaining = await sessions.store.session_objects(sid)
        assert row is not None and row["state"] == "closing"
        assert set(remaining) == set(expected_uris)
        assert set(expected_uris) <= set(retired)
        for u in expected_uris:
            assert Path(urlparse(u).path).is_file(), "object still exists on disk until storage recovers"

    fresh_snaps = SnapshotStore(snaps.base)
    fresh_snaps.base = snaps.base
    delete_order: list[str] = []

    async def _tracked_delete(uri: str) -> None:
        delete_order.append(uri)
        await orig_delete(uri)

    fresh_snaps.delete = _tracked_delete
    restarted_mgr = SessionManager(
        CoreClient("sandbox"), backend, SandboxStore(state_url), fresh_snaps, limits=limits
    )

    pending = await restarted_mgr.store.half_closed()
    assert [r["session_id"] for r in pending[:2]] == [sid_revoked, sid_reset]

    await restarted_mgr.upkeep_once()

    revoked_indices = [delete_order.index(u) for u in tracked_revoked]
    reset_indices = [delete_order.index(u) for u in tracked_reset]
    assert max(revoked_indices) < min(reset_indices), (
        "revoked session objects must be deleted before non-revoked ones"
    )

    for sid, expected_uris in ((sid_revoked, tracked_revoked), (sid_reset, tracked_reset)):
        row = await restarted_mgr.store.session(sid)
        assert row is not None and row["state"] == "closed"
        assert await restarted_mgr.store.session_objects(sid) == []
        for u in expected_uris:
            assert not Path(urlparse(u).path).exists()
