"""Audit regression tests for runtime findings in conclave-sandbox (A26, A29, A84, A22, A24, A30, A28, A23, A25)."""

from __future__ import annotations

import asyncio
import json
import tempfile
import uuid

import httpx
import psycopg
import pytest
from conclave_mcp_kit import ArtifactStore, CoreClient
from mcp import Client
from mcp.client.streamable_http import streamable_http_client
from sandbox_mcp.backends.local import LocalBackend
from sandbox_mcp.config import Limits
from sandbox_mcp.server import create
from sandbox_mcp.snapshots import SnapshotStore
from sandbox_mcp.store import SandboxStore

from tests.conftest import (
    BASE,
    Served,
    _fresh_db,
    cleanup_sandbox_root,
    cleanup_temp_dir,
    register_sandbox_root,
    register_temp_dir,
)


async def _call(core: httpx.Client, broker_url: str, sandbox_url: str, task_id: str, name: str, args: dict | None = None):
    r = core.post(f"{broker_url}/v1/task-tokens", json={"task_id": task_id, "tool": f"sandbox.{name}"})
    assert r.status_code == 200, r.text
    async with (
        httpx.AsyncClient(headers={"Authorization": f"Bearer {r.json()['token']}"}, timeout=60) as http,
        Client(streamable_http_client(f"{sandbox_url}/mcp", http_client=http)) as client,
    ):
        return await client.call_tool(name, args or {})


def _payload(result) -> dict:
    return json.loads(result.content[0].text)["items"][0]


def _text(result) -> str:
    return "".join(getattr(c, "text", "") for c in result.content)


def _new_room(core: httpx.Client, session_url: str, members=("ben",), name="Audit Room") -> str:
    r = core.post(
        f"{session_url}/v1/spaces",
        json={"kind": "private", "name": name, "created_by": "ana", "members": list(members)},
    )
    r.raise_for_status()
    return r.json()["space_id"]


def _new_task(core: httpx.Client, session_url: str, space: str, who: str = "ana", **extra) -> str:
    r = core.post(
        f"{session_url}/v1/tasks",
        json={"space_id": space, "requested_by": who, "agent_role": "analyst", **extra},
    )
    r.raise_for_status()
    return r.json()["task_id"]


@pytest.fixture
def isolated_sandbox(stack):
    started: list[tuple[Served, str, str, str]] = []

    def make(*, limits: Limits | None = None, backend: LocalBackend | None = None, snapshots: SnapshotStore | None = None):
        from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
        from conclave_mcp_kit.server import http_app as kit_http_app

        tag = uuid.uuid4().hex[:8]
        db_name = f"conclave_sandbox_audit_{tag}"
        admin_url = _fresh_db(db_name)
        apply_store_migrations(admin_url, "sandbox_mcp")
        host = BASE.split("@", 1)[-1]
        state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

        root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-audit-root-"))
        snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-audit-snap-"))
        b = backend or LocalBackend(root)
        if snapshots is None:
            snaps = SnapshotStore(f"file://{snap_dir}")
            snaps.base = f"file://{snap_dir}/sandbox-snapshots"
        else:
            snaps = snapshots
        srv = create(
            core=CoreClient("sandbox"),
            backend=b,
            store=SandboxStore(state_url),
            artifacts=ArtifactStore(),
            snapshots=snaps,
            limits=limits or Limits(),
        )
        served = Served(kit_http_app(srv), f"sandbox-audit-{tag}")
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


async def test_a26_transient_health_errors_keep_sandbox_until_grace_expires(core, stack, world, isolated_sandbox):
    """A26: API/network errors on alive()/check_workspace_mark() mean 'unknown' (keep session & variables, retry),
    and only give up after health_unknown_seconds; definite False retires immediately."""
    served, mgr, backend, _snaps, _url = isolated_sandbox(
        limits=Limits().with_(pool_size=0, health_unknown_seconds=1.0),
    )
    s, b, sb_url = stack["session"].url, stack["broker"].url, served.url
    room = _new_room(core, s, name="A26 Room")
    task = _new_task(core, s, room)

    r1 = await _call(core, b, sb_url, task, "python", {"code": "keep_me = 777\nopen('f.txt','w').write('ok')\nkeep_me"})
    assert not r1.is_error, _text(r1)
    p1 = _payload(r1)
    sid, sbx_id = p1["session_id"], p1["sandbox_id"]

    orig_alive = backend.alive
    fail_mode = {"alive": "raise", "flaky_count": 0}

    async def flaky_alive(handle):
        mode = fail_mode["alive"]
        if mode == "raise":
            raise OSError("transient k8s 503 apiserver hiccup")
        if mode == "flaky_once":
            fail_mode["flaky_count"] += 1
            if fail_mode["flaky_count"] == 1:
                raise OSError("single blip")
            return await orig_alive(handle)
        if mode == "dead":
            return False
        return await orig_alive(handle)

    backend.alive = flaky_alive

    # 1. Upkeep round during an API hiccup must NOT destroy or lose the sandbox.
    up1 = await mgr.upkeep_once()
    assert sid not in up1["lost"], f"transient error wrongly lost sandbox: {up1}"
    sess = await mgr.store.session(sid)
    assert sess["sandbox_id"] == sbx_id and sess["state"] in ("ready", "idle")
    assert await orig_alive(backend.handle_for(sbx_id)) is True

    # 2. Single blip during _acquire_lease retries and succeeds transparently, keeping Python variables.
    fail_mode["alive"] = "flaky_once"
    r2 = await _call(core, b, sb_url, task, "python", {"code": "keep_me + 1"})
    assert not r2.is_error, _text(r2)
    p2 = _payload(r2)
    assert p2["sandbox_id"] == sbx_id and p2["result"] == "778"

    # 2b. Tool call during a brief full outage fails transiently WITHOUT destroying the sandbox; once back, variables live!
    fail_mode["alive"] = "raise"
    r2b = await _call(core, b, sb_url, task, "python", {"code": "keep_me + 2"})
    assert r2b.is_error and "unreachable" in _text(r2b).lower()
    fail_mode["alive"] = "ok"
    r2c = await _call(core, b, sb_url, task, "python", {"code": "keep_me + 2"})
    assert not r2c.is_error, _text(r2c)
    p2c = _payload(r2c)
    assert p2c["sandbox_id"] == sbx_id and p2c["result"] == "779"

    # 3. Sustained outage past health_unknown_seconds (1.0s) DOES eventually give up.
    fail_mode["alive"] = "raise"
    up_a = await mgr.upkeep_once()
    assert sid not in up_a["lost"]
    await asyncio.sleep(1.15)
    up_b = await mgr.upkeep_once()
    assert sid in up_b["lost"], f"sustained outage past grace did not give up: {up_b}"
    sess_after = await mgr.store.session(sid)
    assert sess_after["state"] == "stopped" and sess_after["sandbox_id"] is None

    # Restore alive(), start a new sandbox (saved file restored), then verify definite False retires IMMEDIATELY.
    fail_mode["alive"] = "ok"
    r3 = await _call(core, b, sb_url, task, "python", {"code": "open('f.txt').read()"})
    assert not r3.is_error, _text(r3)
    p3 = _payload(r3)
    assert p3["result"] == "ok" and p3["sandbox_id"] != sbx_id

    fail_mode["alive"] = "dead"
    up_dead = await mgr.upkeep_once()
    assert sid in up_dead["lost"]


async def test_a29_switch_deadline_extends_while_transferring(core, stack, world, isolated_sandbox):
    """A29: a slow restore whose bytes keep arriving moves switch_until forward so upkeep never kills it as stuck."""
    served, mgr, backend, snaps, _url = isolated_sandbox(
        limits=Limits().with_(pool_size=0, switch_seconds=1.2),
    )
    s, b, sb_url = stack["session"].url, stack["broker"].url, served.url
    room = _new_room(core, s, name="A29 Switch Room")
    task = _new_task(core, s, room)

    # Create 6 distinct files so restore runs across multiple files.
    code = "\n".join(f"open('f{i}.txt', 'w').write('data-{i}-' + 'z'*200)" for i in range(6)) + "\n'done'"
    r1 = await _call(core, b, sb_url, task, "python", {"code": code})
    assert not r1.is_error, _text(r1)
    p1 = _payload(r1)
    sid, old_sbx = p1["session_id"], p1["sandbox_id"]

    # Force sandbox loss so the next call restores all 6 files into a clean sandbox.
    await mgr.store.lose_sandbox(sid, "lost for test", sandbox_id=old_sbx)
    await backend.destroy(backend.handle_for(old_sbx))

    # Slow down each restored file to 0.35s (~2.1s total > switch_seconds=1.2s).
    orig_load_to_fd = snaps.load_to_fd
    orig_load = snaps.load

    async def slow_load_to_fd(uri, sha, dest_fd):
        await asyncio.sleep(0.35)
        return await orig_load_to_fd(uri, sha, dest_fd)

    async def slow_load(uri, sha):
        if "/blobs/" in uri:
            await asyncio.sleep(0.35)
        return await orig_load(uri, sha)

    snaps.load_to_fd = slow_load_to_fd
    snaps.load = slow_load

    # Start the restoring call concurrently with periodic upkeep_once checks that inspect stuck_switches().
    restore_task = asyncio.create_task(
        _call(core, b, sb_url, task, "python", {"code": "len([open(f'f{i}.txt').read() for i in range(6)])"})
    )
    stuck_seen: list[str] = []
    while not restore_task.done():
        await asyncio.sleep(0.45)
        if not restore_task.done():
            stuck = await mgr.store.stuck_switches()
            if stuck:
                stuck_seen.extend(row["session_id"] for row in stuck)
            await mgr.upkeep_once()

    r2 = await restore_task
    assert not r2.is_error, _text(r2)
    assert _payload(r2)["result"] == "6"
    assert sid not in stuck_seen, f"restore was falsely considered stuck while bytes were arriving: {stuck_seen}"



async def test_a22_only_a_session_that_frees_the_needed_place_is_put_away(core, stack, world, isolated_sandbox):
    """A22: a background run waiting for a background place must not cost people their Python variables."""
    limits = Limits().with_(pool_size=0, yield_own_minutes=0, yield_other_minutes=0)
    _served, mgr, _backend, _snaps, url = isolated_sandbox(limits=limits)

    def session(who: str, background: bool, minutes_ago: int) -> str:
        sid = f"ses_{uuid.uuid4().hex[:10]}"
        with psycopg.connect(url, autocommit=True) as conn:
            conn.execute(
                """insert into sandbox_session (session_id, scope_key, space_id, epoch, root_task_id, started_by, background,
                                                template, state, last_used_at)
                   values (%s, %s, 'spc', 1, 'tsk', %s, %s, 'python', 'idle', now() - make_interval(mins => %s))""",
                (sid, sid, who, background, minutes_ago),
            )
        return sid

    async def picked(who: str, full: str) -> str | None:
        row = await mgr.store.pick_idle(who, full, "holder", limits)
        return row["session_id"] if row else None

    bens = session("ben", False, 60)
    anas = session("ana", False, 30)
    assert await picked("ana", "background") is None
    assert await picked("ana", "person") == anas
    monitor = session("cal", True, 5)
    assert await picked("ana", "person") is None
    assert await picked("ana", "background") == monitor
    assert await picked("ana", "all") == bens


async def test_a23_one_failed_renewal_does_not_end_a_long_step(core, stack, world, isolated_sandbox, monkeypatch):
    """A23: the database answers one renewal with an error; the step keeps its hold on the session."""
    served, mgr, _backend, _snaps, _url = isolated_sandbox(limits=Limits().with_(pool_size=0, lease_seconds=3))
    orig, tries = mgr.store.renew, []

    async def renew(lease_id, seconds):
        tries.append(1)
        if len(tries) == 1:
            raise psycopg.OperationalError("connection reset")
        return await orig(lease_id, seconds)

    monkeypatch.setattr(mgr.store, "renew", renew)
    room = _new_room(core, stack["session"].url, name="A23 Room")
    task = _new_task(core, stack["session"].url, room)
    r = await _call(core, stack["broker"].url, served.url, task, "python", {"code": "import time; time.sleep(5); 'done'"})
    assert _payload(r)["result"] == "done"
    assert len(tries) >= 3


async def test_a24_one_file_that_cannot_be_stored_leaves_the_others_saved(core, stack, world, isolated_sandbox, monkeypatch):
    """A24: the good files are committed, the failing one keeps its last saved copy and is the only one named."""
    served, _mgr, backend, snaps, _url = isolated_sandbox(limits=Limits().with_(pool_size=0, save_retries=1))
    s, b = stack["session"].url, stack["broker"].url
    room = _new_room(core, s, name="A24 Room")
    task = _new_task(core, s, room)
    p1 = _payload(await _call(core, b, served.url, task, "write_file", {"path": "bad.txt", "content": "first"}))

    import hashlib

    broken = {hashlib.sha256(b"second").hexdigest()}
    orig = snaps.save_fd

    async def save_fd(uri, space, fd, **kw):
        if any(sha in uri for sha in broken):
            raise OSError("storage refused this one")
        return await orig(uri, space, fd, **kw)

    monkeypatch.setattr(snaps, "save_fd", save_fd)
    p2 = _payload(
        await _call(
            core, b, served.url, task, "python",
            {"code": "open('bad.txt','w').write('second'); open('good.txt','w').write('kept')"},
        )
    )  # fmt: skip
    assert p2["save_state"] == "partial" and p2["unsaved_files"] == ["bad.txt"]
    assert "storage refused" in p2["save_warning"]

    await backend.destroy(backend.handle_for(p1["sandbox_id"]))
    p3 = _payload(await _call(core, b, served.url, task, "python", {"code": "open('bad.txt').read() + ' ' + open('good.txt').read()"}))
    assert p3["result"] == "first kept"


async def test_a28_a_cut_connection_never_runs_a_step_twice(core, stack, world, isolated_sandbox, monkeypatch):
    """A28: the step was handed over and the answer got lost: its own answer is fetched, and its files are written once."""
    served, _mgr, backend, _snaps, _url = isolated_sandbox(limits=Limits().with_(pool_size=0))
    s, b = stack["session"].url, stack["broker"].url
    room = _new_room(core, s, name="A28 Room")
    task = _new_task(core, s, room)
    _payload(await _call(core, b, served.url, task, "python", {"code": "n = 0"}))

    orig, cut = backend.run, {"on": True, "kill": False}

    async def run(handle, script, timeout, stdin=None, **kw):
        res = await orig(handle, script, timeout, stdin=stdin, **kw)
        if cut["on"] and stdin and timeout > 150:  # only a step waits this long
            cut["on"] = False
            if cut["kill"]:
                import os
                import signal
                from pathlib import Path

                os.kill(int((Path(backend.root) / p1["sandbox_id"] / "ctl" / "pid").read_text()), signal.SIGKILL)
            res.stdout, res.exit_code = "", -9
        return res

    monkeypatch.setattr(backend, "run", run)
    code = "n += 1\nopen('log.txt','a').write('x')\nprint('ran', n)"
    p1 = _payload(await _call(core, b, served.url, task, "python", {"code": code}))
    assert p1["exit_code"] == 0 and p1["stdout"].strip() == "ran 1"
    p2 = _payload(await _call(core, b, served.url, task, "python", {"code": "open('log.txt').read(), n"}))
    assert p2["result"] == "('x', 1)"

    # The supervisor went down with the step: nobody knows how far it got, so it isn't repeated and the agent is told.
    cut.update(on=True, kill=True)
    p3 = _payload(await _call(core, b, served.url, task, "python", {"code": code}))
    assert p3["exit_code"] != 0 and "not run again" in p3["stderr"]
    assert "restarted" in p3["notice"].lower()
    p4 = _payload(await _call(core, b, served.url, task, "python", {"code": "open('log.txt').read(), 'n' in globals()"}))
    assert p4["result"] == "('xx', False)"


def _write_raw(path: bytes, content: bytes) -> None:
    with open(path, "wb") as f:
        f.write(content)


async def test_a30_a_name_that_is_not_text_is_named_and_a_broken_save_keeps_the_result(
    core, stack, world, isolated_sandbox, monkeypatch
):
    """A30: such a file is reported, the rest is saved, and no save error replaces what the step printed."""
    import os

    from sandbox_mcp.backends.base import Backend, readable_name

    assert readable_name("Bericht_\udcfcber.txt") == "Bericht_\ufffdber.txt"
    assert readable_name("Bericht über.txt") is None

    served, mgr, backend, _snaps, _url = isolated_sandbox(limits=Limits().with_(pool_size=0))
    s, b = stack["session"].url, stack["broker"].url
    room = _new_room(core, s, name="A30 Room")
    task = _new_task(core, s, room)
    p1 = _payload(await _call(core, b, served.url, task, "write_file", {"path": "fine.txt", "content": "fine"}))
    handle = backend.handle_for(p1["sandbox_id"])
    try:
        await asyncio.to_thread(_write_raw, os.path.join(os.fsencode(handle["work"]), b"odd_\xfc.txt"), b"odd")
        odd = True
    except OSError:  # this file system takes only valid names
        odd = False
    if odd:
        for scan in (await backend.scan_work(handle, {}), await Backend.scan_work(backend, handle, {})):
            assert [c["path"] for c in scan["changed"]] == ["fine.txt"]
            assert [p for p, _ in scan["over_limit"]] == ["odd_\ufffd.txt"]
        assert "odd_\ufffd.txt" in [f["path"] for f in await backend.list_files(handle)]
        p2 = _payload(await _call(core, b, served.url, task, "write_file", {"path": "more.txt", "content": "more"}))
        assert p2["save_state"] == "partial" and p2["unsaved_files"] == ["odd_\ufffd.txt"]

    async def broken(*_a, **_kw):
        raise ValueError("something nobody thought of")

    monkeypatch.setattr(mgr.store, "commit_save", broken)
    p3 = _payload(await _call(core, b, served.url, task, "python", {"code": "open('late.txt','w').write('x'); print('the answer is 42')"}))
    assert p3["exit_code"] == 0 and "the answer is 42" in p3["stdout"]
    assert p3["save_state"] == "failed" and "nobody thought of" in p3["save_warning"]
