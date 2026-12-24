"""Persistent Python sessions: continuity, isolation, label accumulation, recovery, lifecycle, security, and libraries."""

from __future__ import annotations

import ast
import asyncio
import json
import os
import tempfile
import time
import uuid
from pathlib import Path
from urllib.parse import urlparse

import httpx
import psycopg
import pytest
from conclave_mcp_kit import ArtifactStore, CoreClient
from mcp import Client
from mcp.client.streamable_http import streamable_http_client
from sandbox_mcp import py_worker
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


def _labels(result) -> set[int]:
    return set(result.meta["conclave"]["label_ids"])


def _text(result) -> str:
    return "".join(getattr(c, "text", "") for c in result.content)


def _new_room(core: httpx.Client, session_url: str, members=("ben",), name="Session Room") -> str:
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


def _post_msg(core: httpx.Client, session_url: str, space: str, who: str = "ana") -> str:
    r = core.post(f"{session_url}/v1/spaces/{space}/messages", json={"author": who, "body": {"text": "thread root"}})
    r.raise_for_status()
    return r.json()["message_id"]


async def _artifact(core: httpx.Client, session_url: str, space: str, epoch: int, label_ids: list[int], name: str, data: bytes) -> str:
    uri = await ArtifactStore().put(space, epoch, name, data)
    r = core.post(
        f"{session_url}/v1/artifacts",
        json={"space_id": space, "epoch": epoch, "label_ids": label_ids, "uri": uri, "kind": "csv", "name": name},
    )
    r.raise_for_status()
    return r.json()["artifact_id"]


@pytest.fixture
def custom_sandbox(stack):
    """Spin up an isolated sandbox-mcp server with its own state DB, Limits, root dir, and snapshot dir."""
    started: list[tuple[Served, str, str, str]] = []

    def make(*, limits: Limits | None = None, backend: LocalBackend | None = None):
        from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
        from conclave_mcp_kit.server import http_app as kit_http_app

        tag = uuid.uuid4().hex[:8]
        db_name = f"conclave_sandbox_custom_{tag}"
        admin_url = _fresh_db(db_name)
        apply_store_migrations(admin_url, "sandbox_mcp")
        host = BASE.split("@", 1)[-1]
        state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

        root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-root-"))
        snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-snap-"))
        b = backend or LocalBackend(root)
        snaps = SnapshotStore(f"file://{snap_dir}")
        snaps.base = f"file://{snap_dir}/sandbox-snapshots"
        srv = create(
            core=CoreClient("sandbox"),
            backend=b,
            store=SandboxStore(state_url),
            artifacts=ArtifactStore(),
            snapshots=snaps,
            limits=limits or Limits(),
        )
        served = Served(kit_http_app(srv), f"sandbox-custom-{tag}")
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


async def test_python_persists_across_steps_and_followup_questions(core, stack, world):
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    r1 = await _call(core, b, sb, t1, "python", {"code": "import pandas as pd\ndf = pd.DataFrame({'a': [10, 20, 30]})\nval = 42\nval"})
    assert not r1.is_error, _text(r1)
    p1 = _payload(r1)
    assert p1["exit_code"] == 0 and p1["result"] == "42"
    assert any(v.startswith("df (DataFrame 3x1)") for v in p1["variables"])
    assert any(v.startswith("val (int)") for v in p1["variables"])

    # Step 2 in same task sees df, pd, and val.
    r2 = await _call(core, b, sb, t1, "python", {"code": "int(df['a'].sum()) + val"})
    p2 = _payload(r2)
    assert p2["exit_code"] == 0 and p2["result"] == "102"
    assert p2["session_id"] == p1["session_id"] and p2["sandbox_id"] == p1["sandbox_id"]

    # Follow-up question (a brand new task in the same room) keeps the running Python and files!
    t2 = _new_task(core, s, room, who="ben")
    r3 = await _call(core, b, sb, t2, "python", {"code": "df['b'] = df['a'] * 2\nint(df['b'].sum())"})
    p3 = _payload(r3)
    assert p3["exit_code"] == 0 and p3["result"] == "120"
    assert p3["session_id"] == p1["session_id"] and p3["sandbox_id"] == p1["sandbox_id"]

    # Edited local .py module is automatically re-imported in the running Python.
    await _call(core, b, sb, t2, "write_file", {"path": "calc.py", "content": "FACTOR = 3\n"})
    m1 = _payload(await _call(core, b, sb, t2, "python", {"code": "import calc\ncalc.FACTOR"}))
    assert m1["result"] == "3"
    await _call(core, b, sb, t2, "write_file", {"path": "calc.py", "content": "FACTOR = 9\n"})
    m2 = _payload(await _call(core, b, sb, t2, "python", {"code": "import calc\ncalc.FACTOR"}))
    assert m2["result"] == "9"

    # Office tools run apart from the Python worker and see files created by Python.
    mk = await _call(
        core,
        b,
        sb,
        t2,
        "office_create",
        {
            "format": "xlsx",
            "path": "shared_book.xlsx",
            "title": "Shared",
            "tables": [{"name": "T", "columns": ["K", "V"], "rows": [["sum", 120.0]]}],
            "export_artifact": False,
        },
    )
    assert not mk.is_error, _text(mk)
    seen_by_py = _payload(await _call(core, b, sb, t2, "python", {"code": "import openpyxl; wb = openpyxl.load_workbook('shared_book.xlsx'); wb.sheetnames"}))
    assert seen_by_py["exit_code"] == 0 and "Financial Model" in seen_by_py["result"]


async def test_threads_and_epochs_do_not_mix_data(core, stack, world):
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    root1 = _post_msg(core, s, room)
    root2 = _post_msg(core, s, room)

    t_main = _new_task(core, s, room)
    t_th1 = _new_task(core, s, room, thread_root_id=root1)
    t_th2 = _new_task(core, s, room, thread_root_id=root2)

    await _call(core, b, sb, t_main, "python", {"code": "secret = 'main'\nopen('where.txt', 'w').write('main')"})
    await _call(core, b, sb, t_th1, "python", {"code": "secret = 't1'\nopen('where.txt', 'w').write('t1')"})

    # Thread 2 sees neither main nor thread 1 variables or files.
    check_t2 = _payload(await _call(core, b, sb, t_th2, "python", {"code": "('secret' in globals(), __import__('os').path.exists('where.txt'))"}))
    assert check_t2["result"] == "(False, False)"

    # Thread 1 still has its own variable and file, separate from main.
    assert _payload(await _call(core, b, sb, t_th1, "python", {"code": "(secret, open('where.txt').read())"}))["result"] == "('t1', 't1')"
    assert _payload(await _call(core, b, sb, t_main, "python", {"code": "(secret, open('where.txt').read())"}))["result"] == "('main', 'main')"

    # Adding a new member advances the epoch -> brand new session, old variables and files unreachable.
    core.post(
        f"{s}/v1/principals",
        json={"principal_id": "carl", "display_name": "Carl", "barrier": "public", "groups": ["research", "credit"]},
    ).raise_for_status()
    core.post(f"{s}/v1/spaces/{room}/members", json={"principal_id": "carl", "added_by": "ana"}).raise_for_status()

    t_ep2 = _new_task(core, s, room)
    ep2_check = _payload(await _call(core, b, sb, t_ep2, "python", {"code": "('secret' in globals(), __import__('os').path.exists('where.txt'))"}))
    assert ep2_check["result"] == "(False, False)"
    assert ep2_check["session_id"] != _payload(await _call(core, b, sb, t_main, "list_files"))["session_id"]


async def test_labels_and_inputs_accumulate_across_questions_and_citations_open(core, stack, world):
    """Question 1 loads credit-labeled data; Question 2 exports derived output without calling load_data.
    Question 2's outputs, exported artifact, core read_log, and sandbox_cell citation MUST carry credit."""
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]
    art_id = await _artifact(core, s, room, ep, [world["credit"]], "book.csv", b"issuer,amt\nNorthwind,50\n")

    # Question 1 loads the credit artifact and stores a DataFrame in Python memory.
    q1 = _new_task(core, s, room, who="ana")
    ld = await _call(core, b, sb, q1, "load_data", {"artifact_id": art_id})
    assert not ld.is_error and world["credit"] in _labels(ld)
    c1 = await _call(core, b, sb, q1, "python", {"code": "import pandas as pd\nbook = pd.read_csv('data/book.csv')\nint(book['amt'].sum())"})
    assert _payload(c1)["result"] == "50"

    # Question 2 (a brand new task by Ben, never calls load_data!) computes from `book` and exports a file.
    q2 = _new_task(core, s, room, who="ben")
    c2 = await _call(core, b, sb, q2, "python", {"code": "total = int(book['amt'].sum()) * 2\nopen('out.txt', 'w').write(str(total))\ntotal"})
    assert not c2.is_error, _text(c2)
    p2 = _payload(c2)
    assert p2["result"] == "100"
    assert world["credit"] in _labels(c2), "Q2 output must carry Q1's credit label"

    exp = await _call(core, b, sb, q2, "export", {"path": "out.txt"})
    assert not exp.is_error, _text(exp)
    assert world["credit"] in _labels(exp)
    exp_art = core.get(f"{s}/v1/artifacts/{_payload(exp)['artifact_id']}").json()
    assert world["credit"] in exp_art["label_ids"], "Q2 exported artifact must carry Q1's credit label"

    # Core's read log and sources for Q2 must have credit AND Q1's input!
    q2_labels = core.get(f"{s}/v1/tasks/{q2}/label-set").json()["label_ids"]
    assert world["credit"] in q2_labels
    q2_sources = core.get(f"{s}/v1/tasks/{q2}/sources").json()
    assert any(src["object_ref"] == f"input:{art_id}" for src in q2_sources)

    # Click-to-Verify citation for Q2's sandbox_cell opens for entitled Ben and shows data/book.csv.
    cite = core.get(
        f"{s}/v1/citations",
        params={"server": "sandbox", "object_ref": p2["cell_ref"], "viewer": "ben", "task_id": q2},
    )
    assert cite.status_code == 200, cite.text
    cj = cite.json()
    assert cj["kind"] == "sandbox_cell"
    assert "data/book.csv" in cj["evidence"]["inputs"]
    assert "100" in cj["evidence"]["stdout"]

    # Someone who loses credit entitlement cannot inspect Q2's citation or use the old session,
    # and any new task starts in a clean new epoch with none of epoch 1's variables or files!
    r_tok = core.post(f"{b}/v1/task-tokens", json={"task_id": q2, "tool": "sandbox.python"})
    assert r_tok.status_code == 200
    q2_token = r_tok.json()["token"]
    core.post(f"{s}/v1/entitlements/events", json={"principal_id": "ben", "group_id": "credit", "op": "remove"}).raise_for_status()
    try:
        denied_cite = core.get(
            f"{s}/v1/citations",
            params={"server": "sandbox", "object_ref": p2["cell_ref"], "viewer": "ben", "task_id": q2},
        )
        assert denied_cite.status_code == 404
        async with (
            httpx.AsyncClient(headers={"Authorization": f"Bearer {q2_token}"}, timeout=60) as http,
            Client(streamable_http_client(f"{sb}/mcp", http_client=http)) as client,
        ):
            denied_call = await client.call_tool("python", {"code": "1+1"})
        assert denied_call.is_error and "access changed" in _text(denied_call)

        # A new task starts in epoch 2: clean session, cannot see epoch 1's `book` variable or `data/book.csv`!
        q3 = _new_task(core, s, room, who="ben")
        clean_ep2 = _payload(await _call(core, b, sb, q3, "python", {"code": "('book' in globals(), __import__('os').path.exists('data/book.csv'))"}))
        assert clean_ep2["result"] == "(False, False)" and clean_ep2["session_id"] != p2["session_id"]
    finally:
        core.post(f"{s}/v1/entitlements/events", json={"principal_id": "ben", "group_id": "credit", "op": "add"}).raise_for_status()


async def test_interrupt_crash_recovery_and_busy_turns(core, stack, world, custom_sandbox):
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, _backend, _snaps, _db_url = custom_sandbox(limits=Limits(busy_wait=0.8, pool_size=0))
    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    # 1. Interruptible timeout keeps Python alive and preserves earlier variables!
    await _call(core, b, served.url, t1, "python", {"code": "keep_me = 'alive'"})
    slow = _payload(await _call(core, b, served.url, t1, "python", {"code": "import time\ntime.sleep(10)", "timeout": 1}))
    assert slow["timed_out"] is True and slow["exit_code"] == 130
    after_int = _payload(await _call(core, b, served.url, t1, "python", {"code": "keep_me"}))
    assert after_int["exit_code"] == 0 and after_int["result"] == "alive"

    # 2. Hard crash (os._exit) restarts Python, keeps files, and tells the agent plainly!
    await _call(core, b, served.url, t1, "write_file", {"path": "persisted.txt", "content": "still here"})
    crashed = _payload(await _call(core, b, served.url, t1, "python", {"code": "import os; os._exit(42)"}))
    assert crashed["exit_code"] == -9
    assert "restarted" in crashed.get("notice", "").lower() and "files are still there" in crashed.get("notice", "").lower()
    after_crash = _payload(await _call(core, b, served.url, t1, "python", {"code": "('keep_me' in globals(), open('persisted.txt').read())"}))
    assert after_crash["result"] == "(False, 'still here')"

    # 3. Two concurrent python calls: busy message when longer than busy_wait, turn-taking when shorter!
    t2 = _new_task(core, s, room)
    c_long = asyncio.create_task(_call(core, b, served.url, t1, "python", {"code": "import time; time.sleep(2.2); 'first'"}))
    await asyncio.sleep(0.35)
    c_busy = await _call(core, b, served.url, t2, "python", {"code": "'second'"})
    assert c_busy.is_error and "busy" in _text(c_busy).lower()
    assert _payload(await c_long)["result"] == "first"

    # Now with a short first cell (< busy_wait=0.8s), the second waits its turn and succeeds!
    c_short = asyncio.create_task(_call(core, b, served.url, t1, "python", {"code": "import time; time.sleep(0.3); x = 7; x"}))
    await asyncio.sleep(0.1)
    c_turn = await _call(core, b, served.url, t2, "python", {"code": "x * 3"})
    assert _payload(await c_short)["result"] == "7"
    assert not c_turn.is_error and _payload(c_turn)["result"] == "21"


async def test_idle_snapshot_restore_warm_pool_capacity_and_reset(core, stack, world, custom_sandbox):
    s, b = stack["session"].url, stack["broker"].url
    limits = Limits(
        idle_minutes=0.001,
        retention_days=7,
        max_total=2,
        max_per_person=2,
        pool_size=1,
        queue_wait=1.0,
        yield_own_minutes=60,
        yield_other_minutes=60,
    )
    served, mgr, backend, _snaps, db_url = custom_sandbox(limits=limits)

    # 1. Warm pool creates one clean ready sandbox before any session opens.
    up0 = await mgr.upkeep_once()
    assert len(up0["warmed"]) == 1
    warm_id = up0["warmed"][0]

    room = _new_room(core, s)
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]
    art = await _artifact(core, s, room, ep, [world["credit"]], "rates.csv", b"r\n0.05\n")
    t1 = _new_task(core, s, room)

    # First session claims the warm sandbox!
    t_warm_0 = time.perf_counter()
    ld = _payload(await _call(core, b, served.url, t1, "load_data", {"artifact_id": art}))
    assert ld["sandbox_id"] == warm_id
    first_warm_ms = (time.perf_counter() - t_warm_0) * 1000
    assert first_warm_ms < 10_000

    p1 = _payload(await _call(core, b, served.url, t1, "python", {"code": "mem = 99\nopen('work.txt', 'w').write('saved-ok')\nmem"}))
    assert p1["result"] == "99"
    sid = p1["session_id"]

    # 2. Idle pause packs files into snapshot store (NOT core artifacts!) and destroys the old sandbox.
    await asyncio.sleep(0.15)
    up1 = await mgr.upkeep_once()
    assert sid in up1["stopped_idle"]
    assert not (Path(backend.root) / warm_id).exists(), "used sandbox must be wiped from disk"

    # Snapshot exists on disk under snapshot store, NOT listed in core's space artifacts!
    with psycopg.connect(db_url) as conn:
        srow = conn.execute(
            "select state, sandbox_id, snapshot_uri, snapshot_sha, label_ids from sandbox_session where session_id = %s",
            (sid,),
        ).fetchone()
    assert srow[0] == "stopped" and srow[1] is None and srow[2] and srow[3]
    assert world["credit"] in srow[4]
    snap_path = Path(urlparse(srow[2]).path)
    assert snap_path.is_file()
    room_arts = core.get(f"{s}/v1/spaces/{room}/artifacts", params={"viewer": "ana"}).json()
    assert not any("snapshot" in a["name"] or a["uri"] == srow[2] for a in room_arts)

    # 3. Returning to the session restores files into a NEW clean sandbox, loses variables, tells agent, keeps labels!
    t2 = _new_task(core, s, room)
    resumed = await _call(core, b, served.url, t2, "python", {"code": "('mem' in globals(), open('work.txt').read(), open('data/rates.csv').read().strip())"})
    assert not resumed.is_error, _text(resumed)
    rp = _payload(resumed)
    assert rp["session_id"] == sid and rp["sandbox_id"] != warm_id
    assert rp["result"] == "(False, 'saved-ok', 'r\\n0.05')"
    assert "files were restored" in rp.get("notice", "").lower() and "variables were lost" in rp.get("notice", "").lower()
    assert world["credit"] in _labels(resumed), "labels must survive idle pause and restore"

    # 4. Capacity limit (max_total=2): open a 2nd session, then 3rd hits plain queue message!
    mgr.limits = limits.with_(idle_minutes=60, pool_size=0)
    # Destroy any warm sandbox first so live slots are exact.
    await mgr.upkeep_once()
    room2 = _new_room(core, s)
    room3 = _new_room(core, s)
    r2 = await _call(core, b, served.url, _new_task(core, s, room2), "python", {"code": "2"})
    assert not r2.is_error, _text(r2)
    r3 = await _call(core, b, served.url, _new_task(core, s, room3), "python", {"code": "3"})
    assert r3.is_error and "maximum" in _text(r3).lower() or "in use" in _text(r3).lower()

    # 5. Core "Start fresh" reset marker wipes the session and deletes its snapshot on next use / upkeep!
    core.post(f"{s}/v1/spaces/{room}/python-session/reset", json={"actor": "ana"}).raise_for_status()
    t3 = _new_task(core, s, room)
    fresh = _payload(await _call(core, b, served.url, t3, "python", {"code": "__import__('os').path.exists('work.txt')"}))
    assert fresh["session_id"] != sid and fresh["result"] == "False"
    assert not snap_path.exists(), "reset must delete old snapshot file"

    # Clean up rooms from this test so capacity is free.
    await _call(core, b, served.url, t3, "reset")
    await _call(core, b, served.url, _new_task(core, s, room2), "reset")


async def test_database_invariants_prevent_sandbox_reuse_and_label_shrinking(core, stack, world):
    """0003 triggers & unique index enforce isolation even if application code had a bug."""
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]
    art = await _artifact(core, s, room, ep, [world["credit"]], "x.csv", b"a\n1\n")
    t1 = _new_task(core, s, room)
    ld = _payload(await _call(core, b, sb, t1, "load_data", {"artifact_id": art}))
    sid, sbid = ld["session_id"], ld["sandbox_id"]

    with psycopg.connect(os.environ["SANDBOX_DB_URL"]) as conn:
        # 1. Cannot reassign a used sandbox to another space.
        with pytest.raises(psycopg.errors.RaiseException, match="never changes hands"):
            conn.execute("update sandbox set space_id = 'other_space' where sandbox_id = %s", (sbid,))
        conn.rollback()

        # 2. Cannot hand a used sandbox back out as 'ready'.
        with pytest.raises(psycopg.errors.RaiseException, match="never handed out again"):
            conn.execute("update sandbox set status = 'ready' where sandbox_id = %s", (sbid,))
        conn.rollback()

        # 3. Cannot shrink labels on sandbox or session.
        with pytest.raises(psycopg.errors.RaiseException, match="labels only accumulate"):
            conn.execute("update sandbox set label_ids = '{}' where sandbox_id = %s", (sbid,))
        conn.rollback()
        with pytest.raises(psycopg.errors.RaiseException, match="labels only accumulate"):
            conn.execute("update sandbox_session set label_ids = '{}' where session_id = %s", (sid,))
        conn.rollback()

        # 4. Cannot attach two sessions to one sandbox (enforced by unique index).
        with pytest.raises(psycopg.errors.UniqueViolation):
            conn.execute(
                """insert into sandbox_session (session_id, scope_key, space_id, epoch, root_task_id, started_by, sandbox_id, state)
                   values ('ses_dup', 'chat:dup:e1', %s, %s, 't_dup', 'ana', %s, 'ready')""",
                (room, ep, sbid),
            )
        conn.rollback()


async def test_security_confinement_control_channel_and_no_secrets(core, stack, world, custom_sandbox):
    """Code in one session cannot see another session's folder, server secrets, network, or forge control replies."""
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, backend, _snaps, _db_url = custom_sandbox(limits=Limits(pool_size=0))

    r1_space, r2_space = _new_room(core, s), _new_room(core, s)
    t1, t2 = _new_task(core, s, r1_space), _new_task(core, s, r2_space)
    p1 = _payload(await _call(core, b, served.url, t1, "python", {"code": "open('secret1.txt', 'w').write('TOP_SECRET_1')\n1"}))
    p2 = _payload(await _call(core, b, served.url, t2, "python", {"code": "2"}))

    other_file = str(Path(backend.root) / p1["sandbox_id"] / "work" / "secret1.txt")
    ctl_dir = str(Path(backend.root) / p2["sandbox_id"] / "ctl")

    # 1. No secrets in os.environ.
    env_check = _payload(
        await _call(
            core,
            b,
            served.url,
            t2,
            "python",
            {"code": "[k for k in __import__('os').environ if any(w in k.upper() for w in ('TOKEN', 'SECRET', 'DB_URL', 'AWS', 'KEY'))]"},
        )
    )
    assert env_check["result"] == "[]"

    # 2. On seatbelt / mounts confinement, session 2 cannot read session 1's file or its own control dir.
    if backend.confinement in ("seatbelt", "mounts"):
        probe = _payload(
            await _call(
                core,
                b,
                served.url,
                t2,
                "python",
                {
                    "code": (
                        f"import os, socket\n"
                        f"res = {{}}\n"
                        f"for name, path in [('other', {other_file!r}), ('ctl_pid', {ctl_dir + '/pid'!r})]:\n"
                        f"    try:\n"
                        f"        open(path).read()\n"
                        f"        res[name] = 'READ'\n"
                        f"    except OSError:\n"
                        f"        res[name] = 'BLOCKED'\n"
                        f"try:\n"
                        f"    s = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)\n"
                        f"    s.connect({ctl_dir + '/s'!r})\n"
                        f"    res['sock'] = 'CONNECTED'\n"
                        f"except OSError:\n"
                        f"    res['sock'] = 'BLOCKED'\n"
                        f"try:\n"
                        f"    socket.create_connection(('1.1.1.1', 443), timeout=2)\n"
                        f"    res['net'] = 'OPEN'\n"
                        f"except OSError:\n"
                        f"    res['net'] = 'BLOCKED'\n"
                        f"res"
                    )
                },
            )
        )
        assert probe["result"] == "{'other': 'BLOCKED', 'ctl_pid': 'BLOCKED', 'sock': 'BLOCKED', 'net': 'BLOCKED'}"

    # 3. Protocol sealing: unsigned / wrong-key / wrong-direction replies are rejected by unseal().
    key = bytes.fromhex("ab" * 32)
    other_key = bytes.fromhex("cd" * 32)
    sealed_req = py_worker.seal(key, "request", {"op": "ping", "gen": 1, "nonce": "a" * 32})
    assert py_worker.unseal(key, "request", sealed_req) is not None
    assert py_worker.unseal(key, "reply", sealed_req) is None, "direction separation must prevent reflection"
    assert py_worker.unseal(other_key, "request", sealed_req) is None
    assert py_worker.unseal(key, "reply", b'{"ok":true}\n') is None

    # 4. Clean up.
    await _call(core, b, served.url, t1, "reset")
    await _call(core, b, served.url, t2, "reset")


async def test_pdf_and_finance_libraries_work_inside_sandbox(core, stack, world):
    """Verify pypdf, pdfplumber, reportlab, numpy_financial, scipy, statsmodels, and QuantLib inside sandbox.python."""
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    t = _new_task(core, s, room)

    code = """
import numpy as np
import numpy_financial as npf
import scipy.optimize as opt
import statsmodels.api as sm
import QuantLib as ql
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet
from pypdf import PdfReader
import pdfplumber

# 1. Build a real PDF with text and a gridded table using reportlab.
doc = SimpleDocTemplate("memo.pdf", pagesize=letter)
styles = getSampleStyleSheet()
tbl = Table([["Issuer", "Spread_bps"], ["Northwind", "245"], ["Harbor", "140"]])
tbl.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
doc.build([
    Paragraph("Northwind Credit Review 2026", styles["Title"]),
    tbl,
])

# 2. Read text with pypdf.
reader = PdfReader("memo.pdf")
pypdf_text = reader.pages[0].extract_text()

# 3. Extract table with pdfplumber.
with pdfplumber.open("memo.pdf") as pdf:
    tables = pdf.pages[0].extract_tables()

# 4. Finance calculations: numpy_financial, scipy, statsmodels, QuantLib.
irr = round(float(npf.irr([-100, 10, 10, 110])), 6)
npv = round(float(npf.npv(0.08, [-100, 40, 40, 40])), 4)
root = round(float(opt.brentq(lambda x: x**2 - 2, 1, 2)), 6)
X = sm.add_constant([1.0, 2.0, 3.0, 4.0])
slope = round(float(sm.OLS([3.0, 5.0, 7.0, 9.0], X).fit().params[1]), 6)

today = ql.Date(15, 6, 2026)
ql.Settings.instance().evaluationDate = today
schedule = ql.Schedule(today, ql.Date(15, 6, 2029), ql.Period(ql.Semiannual),
                       ql.UnitedStates(ql.UnitedStates.GovernmentBond),
                       ql.Unadjusted, ql.Unadjusted, ql.DateGeneration.Backward, False)
bond = ql.FixedRateBond(2, 100.0, schedule, [0.05], ql.ActualActual(ql.ActualActual.Bond))
clean_px = round(bond.cleanPrice(0.05, ql.ActualActual(ql.ActualActual.Bond), ql.Compounded, ql.Semiannual), 4)

{
    "pypdf_ok": "Northwind Credit Review 2026" in pypdf_text,
    "table_rows": len(tables[0]) if tables else 0,
    "irr": irr,
    "npv": npv,
    "root": root,
    "slope": slope,
    "clean_px": clean_px,
}
"""
    res = await _call(core, b, sb, t, "python", {"code": code})
    assert not res.is_error, _text(res)
    p = _payload(res)
    assert p["exit_code"] == 0, p["stderr"]
    got = ast.literal_eval(p["result"])
    assert got["pypdf_ok"] is True
    assert got["table_rows"] == 3
    assert abs(got["irr"] - 0.10) < 1e-4
    assert abs(got["npv"] - 3.0839) < 1e-3
    assert abs(got["root"] - 1.414214) < 1e-4
    assert abs(got["slope"] - 2.0) < 1e-4
    assert abs(got["clean_px"] - 100.0) < 0.05


async def test_background_runs_yield_expiry_legacy_and_supervisor_recovery(core, stack, world, custom_sandbox):
    """Covers background-run isolation, idle yield, retention expiry, legacy pre-0003 row adoption, and supervisor crash recovery."""
    s, b = stack["session"].url, stack["broker"].url
    limits = Limits(
        idle_minutes=60,
        background_idle_minutes=0.001,
        retention_days=0.00001,
        max_total=1,
        max_per_person=1,
        pool_size=0,
        queue_wait=5.0,
        yield_own_minutes=0.001,
        yield_other_minutes=0.001,
    )
    served, mgr, backend, _snaps, db_url = custom_sandbox(limits=limits)
    room = _new_room(core, s)

    # 1. Idle yield: room A occupies the single slot, goes past yield_own_minutes, room B automatically pauses room A and takes the slot!
    room_a, room_b = _new_room(core, s), _new_room(core, s)
    ta, tb = _new_task(core, s, room_a), _new_task(core, s, room_b)
    pa = _payload(await _call(core, b, served.url, ta, "python", {"code": "open('a.txt', 'w').write('from-a')\n1"}))
    await asyncio.sleep(0.12)
    pb = _payload(await _call(core, b, served.url, tb, "python", {"code": "open('b.txt', 'w').write('from-b')\n2"}))
    assert pb["result"] == "2" and pb["sandbox_id"] != pa["sandbox_id"]
    with psycopg.connect(db_url) as conn:
        st_a, snap_a = conn.execute(
            "select state, snapshot_uri from sandbox_session where session_id = %s", (pa["session_id"],)
        ).fetchone()
    assert st_a == "stopped" and snap_a
    snap_a_path = Path(urlparse(snap_a).path)
    assert snap_a_path.is_file()

    # 2. Retention expiry: upkeep deletes the expired stopped session and its snapshot file!
    await asyncio.sleep(0.95)
    up_exp = await mgr.upkeep_once()
    assert pa["session_id"] in up_exp["expired"]
    assert not snap_a_path.exists()

    # 3. Supervisor crash recovery: killing the supervisor process rotates generation & key, keeps files, notifies agent!
    ctl_pid_file = Path(backend.root) / pb["sandbox_id"] / "ctl" / "pid"
    sup_pid = int(ctl_pid_file.read_text().strip())
    import signal

    os.kill(sup_pid, signal.SIGKILL)
    await asyncio.sleep(0.1)
    recovered = _payload(await _call(core, b, served.url, tb, "python", {"code": "open('b.txt').read()"}))
    assert recovered["exit_code"] == 0 and recovered["result"] == "from-b"
    assert "restarted" in recovered.get("notice", "").lower()
    with psycopg.connect(db_url) as conn:
        gen = conn.execute("select generation from sandbox_worker where sandbox_id = %s", (pb["sandbox_id"],)).fetchone()[0]
    assert gen >= 2
    await _call(core, b, served.url, tb, "reset")

    # 4. Background run gets its own short-lived session and is closed (not snapshotted) when idle/ended!
    mgr.limits = limits.with_(max_total=4, max_per_person=4, retention_days=7)
    from session_svc.app import db as core_db
    from session_svc.tasks_api import _create_task_in_tx

    with core_db.tx() as conn:
        bg_task = _create_task_in_tx(
            conn, agent_role="analyst", space_id=room, requested_by="ana", purpose="monitor", purpose_ref="m1"
        )["task_id"]
    t_chat = _new_task(core, s, room)
    p_chat = _payload(await _call(core, b, served.url, t_chat, "python", {"code": "chat_v = 1; chat_v"}))
    p_bg = _payload(await _call(core, b, served.url, bg_task, "python", {"code": "open('bg.txt', 'w').write('bg'); 'chat_v' in globals()"}))
    assert p_bg["result"] == "False" and p_bg["session_id"] != p_chat["session_id"]
    await asyncio.sleep(0.12)
    up_bg = await mgr.upkeep_once()
    assert p_bg["session_id"] in up_bg["stopped_idle"]
    with psycopg.connect(db_url) as conn:
        bg_state, bg_snap = conn.execute(
            "select state, snapshot_uri from sandbox_session where session_id = %s", (p_bg["session_id"],)
        ).fetchone()
    assert bg_state == "closed" and bg_snap is None

    # 5. Legacy pre-0003 sandbox adoption: an existing active sandbox without a session row is adopted with its labels!
    room_leg = _new_room(core, s)
    ep_leg = core.get(f"{s}/v1/spaces/{room_leg}").json()["current_epoch"]
    t_leg = _new_task(core, s, room_leg)
    leg_id = f"sbx_legacy_{uuid.uuid4().hex[:8]}"
    leg_handle = await backend.create(leg_id, "python")
    await backend.put_file(leg_handle, "legacy.txt", b"pre-0003")
    with psycopg.connect(db_url, autocommit=True) as conn:
        conn.execute(
            """insert into sandbox (sandbox_id, root_task_id, space_id, epoch, template, backend, handle, label_ids, status)
               values (%s, %s, %s, %s, 'python', 'local', %s, %s, 'active')""",
            (leg_id, t_leg, room_leg, ep_leg, json.dumps(leg_handle), [world["credit"]]),
        )
    adopted = await _call(core, b, served.url, t_leg, "read_file", {"path": "legacy.txt"})
    assert not adopted.is_error, _text(adopted)
    assert _payload(adopted)["sandbox_id"] == leg_id and _payload(adopted)["content"] == "pre-0003"
    assert world["credit"] in _labels(adopted)

    await _call(core, b, served.url, t_chat, "reset")
    await _call(core, b, served.url, t_leg, "reset")

