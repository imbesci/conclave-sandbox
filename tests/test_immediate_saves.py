"""Forced durability, crash, eviction, mid-step save, failure, multi-replica, and security tests for immediate saves."""

from __future__ import annotations

import asyncio
import contextlib
import json
import shutil
import tempfile
import uuid
from pathlib import Path
from urllib.parse import urlparse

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
        httpx.AsyncClient(headers={"Authorization": f"Bearer {r.json()['token']}"}, timeout=90) as http,
        Client(streamable_http_client(f"{sandbox_url}/mcp", http_client=http)) as client,
    ):
        return await client.call_tool(name, args or {})


def _payload(result) -> dict:
    return json.loads(result.content[0].text)["items"][0]


def _text(result) -> str:
    return "".join(getattr(c, "text", "") for c in result.content)


def _new_room(core: httpx.Client, session_url: str, members=("ben",), name="Durability Room") -> str:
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


async def _artifact(
    core: httpx.Client, session_url: str, space: str, epoch: int, label_ids: list[int], name: str, data: bytes
) -> str:
    uri = await ArtifactStore().put(space, epoch, name, data)
    r = core.post(
        f"{session_url}/v1/artifacts",
        json={"space_id": space, "epoch": epoch, "label_ids": label_ids, "uri": uri, "kind": "csv", "name": name},
    )
    r.raise_for_status()
    return r.json()["artifact_id"]


def _snap_files(snaps: SnapshotStore) -> list[Path]:
    root = Path(urlparse(snaps.base).path)
    if not root.exists():
        return []
    return sorted(p for p in root.rglob("*") if p.is_file())


async def _force_kill_sandbox(backend: LocalBackend, sandbox_id: str) -> None:
    """Hard-kill all processes in the sandbox and delete its directory immediately (no idle stop)."""
    handle = backend.handle_for(sandbox_id)
    with contextlib.suppress(Exception):
        await backend.stop_processes(handle)
    box_dir = Path(handle["work"]).parent
    await asyncio.to_thread(shutil.rmtree, box_dir, True)
    assert not box_dir.exists()


@pytest.fixture
def isolated_env(stack, world):
    """Create isolated Postgres sandbox DB + SnapshotStore, supporting 1 or 2 replicas."""
    cleanups: list[tuple[list[Served], str, list[str], list[str]]] = []

    def make(*, limits: Limits | None = None, replicas: int = 1, shared_root: bool = False):
        from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
        from conclave_mcp_kit.server import http_app as kit_http_app

        tag = uuid.uuid4().hex[:8]
        db_name = f"conclave_sandbox_imm_{tag}"
        admin_url = _fresh_db(db_name)
        apply_store_migrations(admin_url, "sandbox_mcp")
        host = BASE.split("@", 1)[-1]
        state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

        snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-imm-snap-"))
        temp_dirs = [snap_dir]
        roots: list[str] = []
        common_root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-imm-root-")) if shared_root else None
        if common_root:
            roots.append(common_root)

        servers = []
        served_list: list[Served] = []
        for idx in range(replicas):
            root = common_root or register_sandbox_root(tempfile.mkdtemp(prefix=f"sbx-imm-r{idx}-"))
            if not shared_root:
                roots.append(root)
            b = LocalBackend(root)
            snaps = SnapshotStore(f"file://{snap_dir}")
            snaps.base = f"file://{snap_dir}/sandbox-snapshots"
            srv = create(
                core=CoreClient("sandbox"),
                backend=b,
                store=SandboxStore(state_url),
                artifacts=ArtifactStore(),
                snapshots=snaps,
                limits=limits or Limits(pool_size=0),
            )
            served = Served(kit_http_app(srv), f"sandbox-imm-{tag}-{idx}")
            served_list.append(served)
            servers.append((served, srv._sessions, b, snaps, state_url))
        cleanups.append((served_list, db_name, roots, temp_dirs))
        return servers[0] if replicas == 1 else servers

    try:
        yield make
    finally:
        for served_list, db_name, roots, temp_dirs in cleanups:
            for s in served_list:
                s.stop()
            for r in roots:
                cleanup_sandbox_root(r)
            for d in temp_dirs:
                cleanup_temp_dir(d)
            with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
                conn.execute(f"drop database if exists {db_name} with (force)")


async def test_kill_right_after_every_mutating_tool_restores_exact_files(core, stack, world, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env()
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)
    art_id = await _artifact(core, s, room, 1, [world["credit"]], "prices.csv", b"ticker,px\nAAPL,200\n")

    # Exercise every mutating tool before killing the sandbox.
    r_py = _payload(await _call(core, b, sb, t1, "python", {"code": "x = 77\nopen('py.txt', 'w').write('from-python')\nx"}))
    assert r_py["result"] == "77"
    await _call(core, b, sb, t1, "write_file", {"path": "sub/note.md", "content": "# Saved Immediately\n"})
    await _call(core, b, sb, t1, "exec", {"command": "printf 'from-shell' > sh.txt"})
    await _call(core, b, sb, t1, "load_data", {"artifact_id": art_id, "path": "data/prices.csv"})
    r_off = await _call(
        core,
        b,
        sb,
        t1,
        "office_create",
        {
            "format": "xlsx",
            "path": "model.xlsx",
            "title": "Quick Model",
            "export_artifact": False,
            "tables": [{"name": "Summary", "columns": ["Metric", "Value"], "rows": [["Rev", 100]]}],
        },
    )
    assert not r_off.is_error, _text(r_off)
    old_box = r_py["sandbox_id"]
    sess_id = r_py["session_id"]

    # Confirm saves exist immediately on disk under the isolated prefix, NOT listed as core artifacts.
    sess_row = await mgr.store.session(sess_id)
    assert sess_row["save_state"] == "saved" and sess_row["save_seq"] >= 5
    assert sess_row["snapshot_files"] == 5
    assert _snap_files(snaps)
    arts = core.get(f"{s}/v1/spaces/{room}/artifacts", params={"viewer": "ana"}).json()
    assert isinstance(arts, list)
    assert all("sandbox-snapshots" not in str(a.get("uri", "")) for a in arts)

    # Kill the sandbox by force right after the step — NO idle pause!
    await _force_kill_sandbox(backend, old_box)

    # Next call transparently brings up a clean sandbox, restores every file, and tells the agent variables are lost.
    r_back = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import os\n"
                    "has_x = 'x' in globals()\n"
                    "data = {\n"
                    "  'py': open('py.txt').read(),\n"
                    "  'note': open('sub/note.md').read(),\n"
                    "  'sh': open('sh.txt').read(),\n"
                    "  'csv': open('data/prices.csv').read(),\n"
                    "  'xlsx_ok': os.path.getsize('model.xlsx') > 1000,\n"
                    "  'has_x': has_x,\n"
                    "}\n"
                    "import json; json.dumps(data)"
                )
            },
        )
    )
    assert r_back["session_id"] == sess_id
    assert r_back["sandbox_id"] != old_box
    assert "restored" in r_back.get("notice", "").lower()
    assert "variables were lost" in r_back.get("notice", "").lower()
    restored = json.loads(r_back["result"])
    assert restored == {
        "py": "from-python",
        "note": "# Saved Immediately\n",
        "sh": "from-shell",
        "csv": "ticker,px\nAAPL,200\n",
        "xlsx_ok": True,
        "has_x": False,
    }


async def test_files_saved_even_on_error_timeout_interrupt_and_dead_worker(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env()
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    # 1. Step ends by Python exception.
    r_err = _payload(await _call(core, b, sb, t1, "python", {"code": "open('on_err.txt', 'w').write('err-data')\nraise ValueError('boom')"}))
    assert r_err["exit_code"] != 0
    await _force_kill_sandbox(backend, r_err["sandbox_id"])

    # 2. Step ends by dead worker (os._exit).
    r_dead = _payload(
        await _call(core, b, sb, t1, "python", {"code": "import os\nopen('on_dead.txt', 'w').write('dead-data')\nos._exit(42)"})
    )
    assert r_dead["exit_code"] != 0
    await _force_kill_sandbox(backend, r_dead["sandbox_id"])

    # 3. Step ends by timeout.
    r_to = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "import time\nwith open('on_to.txt', 'w') as f:\n    f.write('to-data')\ntime.sleep(30)", "timeout": 2},
        )
    )
    assert r_to["timed_out"] is True
    await _force_kill_sandbox(backend, r_to["sandbox_id"])

    # 4. Step ends by interrupt.
    r_init = _payload(await _call(core, b, sb, t1, "python", {"code": "1"}))
    sbx_id = r_init["sandbox_id"]
    w = await mgr.store.worker(sbx_id)

    async def _run_long():
        return await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import time\n"
                    "with open('on_int.txt', 'w') as f:\n"
                    "    f.write('int-data')\n"
                    "time.sleep(30)"
                ),
                "timeout": 25,
            },
        )

    long_task = asyncio.create_task(_run_long())
    await asyncio.sleep(0.5)
    assert await mgr.worker.interrupt(backend.handle_for(sbx_id), w["control_key"], int(w["generation"]))
    r_int = _payload(await long_task)
    assert r_int["exit_code"] != 0
    await _force_kill_sandbox(backend, sbx_id)

    # Come back and verify ALL FOUR files survived forced kills!
    check = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import json; json.dumps({"
                    "'err': open('on_err.txt').read(), "
                    "'dead': open('on_dead.txt').read(), "
                    "'to': open('on_to.txt').read(), "
                    "'int': open('on_int.txt').read()})"
                )
            },
        )
    )
    assert json.loads(check["result"]) == {
        "err": "err-data",
        "dead": "dead-data",
        "to": "to-data",
        "int": "int-data",
    }


async def test_kill_mid_long_step_saves_completed_and_never_saves_half_written_file(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env(
        limits=Limits(pool_size=0, save_interval_seconds=0.35, save_settle_seconds=0.25)
    )
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    # Step 1 commits a complete report.txt v1.
    r1 = _payload(await _call(core, b, sb, t1, "write_file", {"path": "report.txt", "content": "complete-v1"}))
    sess_id = r1["session_id"]
    box_id = r1["sandbox_id"]
    seq_before = (await mgr.store.session(sess_id))["save_seq"]

    # Step 2: finishes part1.txt quickly, then holds report.txt AND new streaming.bin OPEN FOR WRITING mid-step!
    long_code = (
        "import time\n"
        "with open('part1.txt', 'w') as f:\n"
        "    f.write('completed-mid-step')\n"
        "f_ov = open('report.txt', 'w')\n"
        "f_ov.write('HALF-WRITTEN-V2')\n"
        "f_ov.flush()\n"
        "f_new = open('streaming.bin', 'wb')\n"
        "f_new.write(b'PARTIAL-NEW-FILE')\n"
        "f_new.flush()\n"
        "time.sleep(25)\n"
    )
    step_task = asyncio.create_task(_call(core, b, sb, t1, "python", {"code": long_code, "timeout": 30}))

    # Wait until periodic save commits part1.txt while the step is still running!
    for _ in range(40):
        row = await mgr.store.session(sess_id)
        if row and int(row["save_seq"]) > seq_before:
            break
        await asyncio.sleep(0.15)
    else:
        pytest.fail("periodic mid-step save never committed part1.txt")

    # Kill the sandbox by force right in the middle of the long step!
    await _force_kill_sandbox(backend, box_id)
    with contextlib.suppress(Exception):
        await asyncio.wait_for(step_task, timeout=15)

    # Come back and check restored files:
    # - part1.txt MUST be present (saved mid-step)
    # - report.txt MUST still be 'complete-v1' (NOT 'HALF-WRITTEN-V2')
    # - streaming.bin MUST NOT exist (not saved while still open for write)
    r_after = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import json, os; json.dumps({"
                    "'part1': open('part1.txt').read(), "
                    "'report': open('report.txt').read(), "
                    "'has_streaming': os.path.exists('streaming.bin')})"
                )
            },
        )
    )
    assert r_after["sandbox_id"] != box_id
    assert "restored" in r_after.get("notice", "").lower()
    assert json.loads(r_after["result"]) == {
        "part1": "completed-mid-step",
        "report": "complete-v1",
        "has_streaming": False,
    }


async def test_kill_between_blob_write_and_manifest_switch_keeps_consistent_prior_manifest(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env(limits=Limits(pool_size=0, blob_gc_seconds=0.0))
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    # Step 1 commits consistent v1 set {a.txt: v1, b.txt: keep}.
    r1 = _payload(
        await _call(
            core, b, sb, t1, "python", {"code": "open('a.txt', 'w').write('v1')\nopen('b.txt', 'w').write('keep')"}
        )
    )
    sess_id = r1["session_id"]
    box_id = r1["sandbox_id"]
    seq_v1 = (await mgr.store.session(sess_id))["save_seq"]

    # Inject a forced kill right AFTER blobs + new manifest JSON are written, and BEFORE Postgres manifest switch!
    hook_fired = []

    async def kill_before_commit(sid: str, next_seq: int, manifest_uri: str) -> None:
        hook_fired.append((sid, next_seq, manifest_uri))
        assert Path(urlparse(manifest_uri).path).is_file()
        await _force_kill_sandbox(backend, box_id)
        raise RuntimeError("simulated crash between blob/manifest upload and atomic switch")

    mgr._before_commit_hook = kill_before_commit
    r2 = await _call(
        core,
        b,
        sb,
        t1,
        "python",
        {"code": "import os\nopen('a.txt', 'w').write('v2')\nopen('c.txt', 'w').write('new')\nos.remove('b.txt')"},
    )
    assert hook_fired, "before-commit hook did not run"
    assert r2.is_error or "crash" in _text(r2).lower()
    mgr._before_commit_hook = None

    # Live pointer in DB is still strictly v1!
    row = await mgr.store.session(sess_id)
    assert int(row["save_seq"]) == seq_v1

    # Restore gets the exact consistent v1 set (no partial v2 mix!).
    r3 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import json, os; json.dumps({"
                    "'a': open('a.txt').read(), "
                    "'b': open('b.txt').read(), "
                    "'has_c': os.path.exists('c.txt')})"
                )
            },
        )
    )
    assert r3["sandbox_id"] != box_id
    assert json.loads(r3["result"]) == {"a": "v1", "b": "keep", "has_c": False}

    # Upkeep GC cleans up the uncommitted manifest AND orphan v2/c.txt blobs from storage and DB!
    uncommitted_uri = hook_fired[0][2]
    assert Path(urlparse(uncommitted_uri).path).is_file()
    summary = await mgr.upkeep_once()
    assert uncommitted_uri in summary["gc_manifests"]
    assert len(summary["gc_blobs"]) >= 2
    assert not Path(urlparse(uncommitted_uri).path).exists()


async def test_deletions_renames_zero_reupload_and_blob_gc(core, stack, isolated_env, monkeypatch):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(limits=Limits(pool_size=0, blob_gc_seconds=0.0))
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    # Step 1 creates alpha.txt and beta.txt.
    r1 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "open('alpha.txt', 'w').write('payload-alpha-12345')\nopen('beta.txt', 'w').write('payload-beta-67890')"},
        )
    )
    sess_id = r1["session_id"]

    # Spy on blob uploads during rename + delete.
    blob_uploads: list[str] = []
    orig_save_fd = snaps.save_fd

    async def counting_save_fd(uri, space, fd, **kw):
        blob_uploads.append(uri)
        return await orig_save_fd(uri, space, fd, **kw)

    monkeypatch.setattr(snaps, "save_fd", counting_save_fd)

    # Step 2 renames alpha.txt -> moved/alpha2.txt and deletes beta.txt.
    r2 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "import os; os.makedirs('moved', exist_ok=True); os.rename('alpha.txt', 'moved/alpha2.txt'); os.remove('beta.txt')"},
        )
    )
    assert blob_uploads == [], f"rename should reuse existing blob without re-uploading, got {blob_uploads}"

    # Kill sandbox and verify rename + deletion are faithfully restored!
    await _force_kill_sandbox(backend, r2["sandbox_id"])
    r3 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import json, os; json.dumps({"
                    "'moved': open('moved/alpha2.txt').read(), "
                    "'has_old': os.path.exists('alpha.txt'), "
                    "'has_beta': os.path.exists('beta.txt')})"
                )
            },
        )
    )
    assert json.loads(r3["result"]) == {"moved": "payload-alpha-12345", "has_old": False, "has_beta": False}

    # Upkeep GC deletes the unreferenced beta.txt blob and superseded manifest while keeping alpha's blob.
    summary = await mgr.upkeep_once()
    assert len(summary["gc_blobs"]) == 1
    assert len(summary["gc_manifests"]) >= 1
    remaining_blobs = await mgr.store.all("select sha256 from sandbox_object where session_id = %s and kind = 'blob'", sess_id)
    assert len(remaining_blobs) == 1

    # Delete the last file, kill sandbox, verify empty workspace restores as empty.
    r4 = _payload(await _call(core, b, sb, t1, "python", {"code": "import os; os.remove('moved/alpha2.txt')"}))
    await _force_kill_sandbox(backend, r4["sandbox_id"])
    listed = _payload(await _call(core, b, sb, t1, "list_files"))
    assert [f for f in listed["files"] if f["type"] == "file"] == []


async def test_storage_failure_retries_warns_keeps_sandbox_alive_and_recovers(core, stack, isolated_env, monkeypatch):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(
        limits=Limits(
            pool_size=0,
            save_retries=3,
            idle_minutes=0.0005,
            snapshot_max_file_bytes=4_000,
            snapshot_max_bytes=12_000,
        )
    )
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    # Step 1 succeeds.
    r1 = _payload(await _call(core, b, sb, t1, "write_file", {"path": "ok.txt", "content": "saved-ok"}))
    sess_id = r1["session_id"]
    box_id = r1["sandbox_id"]
    assert "save_warning" not in r1

    # Break storage: fail every upload and manifest save.
    attempts = 0
    orig_save_fd = snaps.save_fd
    orig_save = snaps.save

    async def failing_save_fd(*a, **kw):
        nonlocal attempts
        attempts += 1
        raise OSError("simulated S3 outage")

    async def failing_save(*a, **kw):
        nonlocal attempts
        attempts += 1
        raise OSError("simulated S3 outage")

    monkeypatch.setattr(snaps, "save_fd", failing_save_fd)
    monkeypatch.setattr(snaps, "save", failing_save)

    # Step 2 writes unsaved.txt -> retries 3x, reports failure naming the file, records failed state in DB.
    r2 = _payload(await _call(core, b, sb, t1, "write_file", {"path": "unsaved.txt", "content": "needs-save"}))
    assert attempts >= 3
    assert r2["save_state"] == "failed"
    assert "unsaved.txt" in r2["unsaved_files"]
    assert "unsaved.txt" in r2["save_warning"]

    row = await mgr.store.session(sess_id)
    assert row["save_state"] == "failed"
    assert "unsaved.txt" in row["unsaved_files"]
    assert "outage" in row["save_error"]

    # Idle upkeep MUST NOT destroy the sandbox while saving is failing!
    await asyncio.sleep(0.1)
    up = await mgr.upkeep_once()
    assert sess_id not in up["stopped_idle"]
    row2 = await mgr.store.session(sess_id)
    assert row2["state"] == "idle" and row2["sandbox_id"] == box_id
    assert await backend.alive(backend.handle_for(box_id))

    # Storage recovers: next step saves BOTH unsaved.txt and recovered.txt cleanly!
    monkeypatch.setattr(snaps, "save_fd", orig_save_fd)
    monkeypatch.setattr(snaps, "save", orig_save)
    r3 = _payload(await _call(core, b, sb, t1, "write_file", {"path": "recovered.txt", "content": "back-online"}))
    assert "save_warning" not in r3
    row3 = await mgr.store.session(sess_id)
    assert row3["save_state"] == "saved" and row3["unsaved_files"] == [] and row3["save_error"] == ""

    # Oversized file (> 4,000 bytes) reports partial save naming huge.bin while still saving sibling small.txt.
    r4 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "open('huge.bin', 'wb').write(b'x' * 6000)\nopen('small.txt', 'w').write('fits')"},
        )
    )
    assert r4["save_state"] == "partial"
    assert r4["unsaved_files"] == ["huge.bin"]
    assert "huge.bin" in r4["save_warning"]

    # Idle upkeep also keeps sandbox alive while partial/unsaved files exist!
    await asyncio.sleep(0.1)
    up2 = await mgr.upkeep_once()
    assert sess_id not in up2["stopped_idle"]
    assert (await mgr.store.session(sess_id))["sandbox_id"] == box_id

    # If the sandbox IS killed anyway, all saved files (ok.txt, unsaved.txt, recovered.txt, small.txt) restore!
    await _force_kill_sandbox(backend, box_id)
    r5 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import json, os; json.dumps({"
                    "'ok': open('ok.txt').read(), 'u': open('unsaved.txt').read(), "
                    "'rec': open('recovered.txt').read(), 'sm': open('small.txt').read(), "
                    "'has_huge': os.path.exists('huge.bin')})"
                )
            },
        )
    )
    assert json.loads(r5["result"]) == {
        "ok": "saved-ok",
        "u": "needs-save",
        "rec": "back-online",
        "sm": "fits",
        "has_huge": False,
    }


async def test_two_replicas_handoff_after_node_loss_and_shared_operation(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    # Two replicas with SEPARATE local sandbox roots (simulating two nodes / server restart + lost node).
    (srv1, _, back1, _, _), (srv2, _, _, _, _) = isolated_env(replicas=2, shared_root=False)

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    # Replica 1 runs step 1 and writes a file.
    r1 = _payload(await _call(core, b, srv1.url, t1, "python", {"code": "open('r1.txt', 'w').write('from-replica-1')\nval = 10\nval"}))
    assert r1["result"] == "10"
    sess_id = r1["session_id"]
    box1 = r1["sandbox_id"]

    # Replica 1 dies / node vanishes; Replica 2 takes over the very next call!
    srv1.stop()
    await _force_kill_sandbox(back1, box1)

    r2 = _payload(
        await _call(
            core,
            b,
            srv2.url,
            t1,
            "python",
            {"code": "txt = open('r1.txt').read()\nopen('r2.txt', 'w').write(txt + '+r2')\ntxt"},
        )
    )
    assert r2["session_id"] == sess_id
    assert r2["sandbox_id"] != box1
    assert r2["result"] == "from-replica-1"
    assert "restored" in r2.get("notice", "").lower()

    # Now verify two replicas sharing the SAME live sandbox (as in K8s) see each other's commits incrementally.
    (sh1, _, _, _, _), (sh2, shm2, _, _, _) = isolated_env(replicas=2, shared_root=True)
    room2 = _new_room(core, s, name="Shared Replicas Room")
    t2 = _new_task(core, s, room2)
    a1 = _payload(await _call(core, b, sh1.url, t2, "write_file", {"path": "one.txt", "content": "1"}))
    a2 = _payload(await _call(core, b, sh2.url, t2, "write_file", {"path": "two.txt", "content": "2"}))
    assert a1["session_id"] == a2["session_id"] and a1["sandbox_id"] == a2["sandbox_id"]
    row = await shm2.store.session(a1["session_id"])
    assert set((row["snapshot_manifest"] or {}).keys()) == {"one.txt", "two.txt"}


async def test_epoch_change_background_run_and_security_protections(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(limits=Limits(pool_size=0, blob_gc_seconds=0.0))
    sb = served.url

    # 1. Epoch change makes earlier saves unreachable and deletes them on upkeep.
    room = _new_room(core, s, members=("ben",))
    t_e1 = _new_task(core, s, room)
    r_e1 = _payload(await _call(core, b, sb, t_e1, "write_file", {"path": "epoch1.txt", "content": "confidential-e1"}))
    sess_e1 = r_e1["session_id"]
    e1_files = [p for p in _snap_files(snaps) if sess_e1 in str(p)]
    assert len(e1_files) >= 2  # at least 1 blob + 1 manifest

    # Add a member -> bumps epoch to 2!
    core.post(
        f"{s}/v1/principals",
        json={"principal_id": "carl_imm", "display_name": "Carl", "barrier": "public", "groups": ["research", "credit"]},
    ).raise_for_status()
    r_add = core.post(f"{s}/v1/spaces/{room}/members", json={"principal_id": "carl_imm", "added_by": "ana"})
    r_add.raise_for_status()
    t_e2 = _new_task(core, s, room)
    r_e2 = _payload(await _call(core, b, sb, t_e2, "list_files"))
    assert r_e2["session_id"] != sess_e1
    assert [f for f in r_e2["files"] if f["type"] == "file"] == []

    # Finish epoch-1 task so epoch 1 has no in-flight answer; upkeep closes epoch-1 session and deletes every blob & manifest!
    core.post(f"{s}/v1/tasks/{t_e1}/status", json={"status": "done"}).raise_for_status()
    up = await mgr.upkeep_once()
    assert sess_e1 in up["closed_scopes"]
    assert [p for p in _snap_files(snaps) if sess_e1 in str(p)] == []

    # 2. Background run saves while running (survives kill mid-run) and deletes all saves when run ends!
    bg_room = _new_room(core, s, name="BG Room")
    bg_task = _new_task(core, s, bg_room)
    from tests.conftest import PREFIX

    with psycopg.connect(f"{BASE}/{PREFIX}_core", autocommit=True) as conn:
        conn.execute("update task set purpose = 'monitor' where task_id = %s", (bg_task,))
    r_bg1 = _payload(await _call(core, b, sb, bg_task, "write_file", {"path": "bg_step.txt", "content": "bg-alive"}))
    bg_sess = r_bg1["session_id"]
    assert (await mgr.store.session(bg_sess))["background"] is True
    assert [p for p in _snap_files(snaps) if bg_sess in str(p)]

    # Kill sandbox mid-background-run -> next step restores bg_step.txt!
    await _force_kill_sandbox(backend, r_bg1["sandbox_id"])
    r_bg2 = _payload(await _call(core, b, sb, bg_task, "read_file", {"path": "bg_step.txt"}))
    assert r_bg2["content"] == "bg-alive"

    # End background run -> upkeep deletes every blob & manifest!
    core.post(f"{s}/v1/tasks/{bg_task}/status", json={"status": "cancelled"}).raise_for_status()
    up_bg = await mgr.upkeep_once()
    assert bg_sess in up_bg["closed_scopes"]
    assert [p for p in _snap_files(snaps) if bg_sess in str(p)] == []

    # 3. Symlinks and FIFOs in /work cannot pull anything else in or hang saving.
    sec_room = _new_room(core, s, name="Sec Room")
    t_sec = _new_task(core, s, sec_room)
    r_sec = _payload(
        await _call(
            core,
            b,
            sb,
            t_sec,
            "python",
            {
                "code": (
                    "import os\n"
                    "open('legit.txt', 'w').write('clean')\n"
                    "os.symlink('/etc/hosts', 'link_hosts')\n"
                    "os.mkfifo('hang_pipe')\n"
                )
            },
        )
    )
    sec_sess = r_sec["session_id"]
    row_sec = await mgr.store.session(sec_sess)
    assert set((row_sec["snapshot_manifest"] or {}).keys()) == {"legit.txt"}
    await _force_kill_sandbox(backend, r_sec["sandbox_id"])
    r_sec2 = _payload(
        await _call(
            core,
            b,
            sb,
            t_sec,
            "python",
            {
                "code": (
                    "import json, os; json.dumps({"
                    "'legit': open('legit.txt').read(), "
                    "'has_link': os.path.lexists('link_hosts'), "
                    "'has_fifo': os.path.lexists('hang_pipe')})"
                )
            },
        )
    )
    assert json.loads(r_sec2["result"]) == {"legit": "clean", "has_link": False, "has_fifo": False}

    # 4. Tampered manifest on disk fails closed (SHA mismatch -> SnapshotMissing -> clean workspace + notice).
    row_sec2 = await mgr.store.session(sec_sess)
    man_path = Path(urlparse(row_sec2["snapshot_uri"]).path)
    man_path.write_text(man_path.read_text().replace("legit.txt", "forged.txt"))
    await _force_kill_sandbox(backend, r_sec2["sandbox_id"])
    r_tamper = _payload(await _call(core, b, sb, t_sec, "list_files"))
    assert "no longer available" in r_tamper.get("notice", "").lower()
    assert [f for f in r_tamper["files"] if f["type"] == "file"] == []


async def test_kubernetes_pod_eviction_end_to_end_restores_in_new_pod(core, stack, world):
    """Simulate a Kubernetes pod eviction mid-session: SessionManager detects Evicted, deletes claim, restores into pod 2."""
    from types import SimpleNamespace

    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from conclave_mcp_kit.server import http_app as kit_http_app
    from sandbox_mcp.backends.kubernetes import KubernetesBackend

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sandbox_k8s_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-k8s-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-k8s-snap-"))
    local = LocalBackend(root)
    pod_dirs: dict[str, dict] = {}
    evicted_pods: set[str] = set()
    deleted_claims: list[str] = []
    pod_counter = 0

    class FakeK8sCustom:
        def create_namespaced_custom_object(self, group, version, ns, plural, body):
            nonlocal pod_counter
            pod_counter += 1
            self.last_pod = f"pool-pod-{pod_counter}"

        def get_namespaced_custom_object(self, group, version, ns, plural, name):
            if plural == "sandboxclaims":
                return {"status": {"sandbox": {"name": self.last_pod}}}
            return {"status": {"selector": f"pod={self.last_pod}"}}

        def delete_namespaced_custom_object(self, group, version, ns, plural, name):
            deleted_claims.append(name)

    class FakeK8sCore:
        def list_namespaced_pod(self, ns, label_selector):
            pod_name = label_selector.split("=", 1)[1]
            pod = SimpleNamespace(
                metadata=SimpleNamespace(name=pod_name, deletion_timestamp=None),
                status=SimpleNamespace(phase="Running", reason=None, container_statuses=[SimpleNamespace(ready=True)]),
            )
            return SimpleNamespace(items=[pod])

        def read_namespaced_pod(self, name, ns):
            if name in evicted_pods:
                return SimpleNamespace(
                    metadata=SimpleNamespace(name=name, deletion_timestamp=None),
                    status=SimpleNamespace(
                        phase="Failed", reason="Evicted", container_statuses=[SimpleNamespace(ready=False)]
                    ),
                )
            return SimpleNamespace(
                metadata=SimpleNamespace(name=name, deletion_timestamp=None),
                status=SimpleNamespace(phase="Running", reason=None, container_statuses=[SimpleNamespace(ready=True)]),
            )

    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeK8sCustom(), FakeK8sCore()))
    orig_create = kb.create

    async def bridged_create(sandbox_id: str, template: str) -> dict:
        h = await orig_create(sandbox_id, template)
        pod_dirs[h["pod"]] = await local.create(h["pod"], template)
        return h

    async def bridged_run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
        lh = pod_dirs[handle["pod"]]
        return await local.run(lh, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds)

    kb.create = bridged_create
    kb.run = bridged_run
    kb.work_dir = lambda h: local.work_dir(pod_dirs[h["pod"]])
    kb.control_dir = lambda h: local.control_dir(pod_dirs[h["pod"]])
    kb.python = local.python
    kb.runner_config = lambda h: local.runner_config(pod_dirs[h["pod"]])

    snaps = SnapshotStore(f"file://{snap_dir}")
    snaps.base = f"file://{snap_dir}/sandbox-snapshots"
    srv = create(
        core=CoreClient("sandbox"),
        backend=kb,
        store=SandboxStore(state_url),
        artifacts=ArtifactStore(),
        snapshots=snaps,
        limits=Limits(pool_size=0),
    )
    served = Served(kit_http_app(srv), f"sandbox-k8s-{tag}")
    try:
        s, b, sb = stack["session"].url, stack["broker"].url, served.url
        room = _new_room(core, s, name="K8s Eviction Room")
        t1 = _new_task(core, s, room)

        # Pod 1 runs Python and writes output.csv.
        r1 = _payload(
            await _call(core, b, sb, t1, "python", {"code": "open('output.csv', 'w').write('k,v\\n1,42\\n')\nstate = 'in-mem'\nstate"})
        )
        assert r1["result"] == "in-mem"
        old_sbx = r1["sandbox_id"]
        old_pod = (await srv._sessions.store.sandbox(old_sbx))["handle"]["pod"]

        # Evict Pod 1!
        evicted_pods.add(old_pod)
        await local.destroy(pod_dirs[old_pod])

        # Next call detects eviction via KubernetesBackend.alive(), deletes evicted claim, starts Pod 2, restores output.csv!
        r2 = _payload(
            await _call(
                core,
                b,
                sb,
                t1,
                "python",
                {"code": "import json; json.dumps({'csv': open('output.csv').read(), 'has_state': 'state' in globals()})"},
            )
        )
        assert r2["sandbox_id"] != old_sbx
        assert f"sbx-{old_sbx}" in deleted_claims
        assert "restored" in r2.get("notice", "").lower()
        assert json.loads(r2["result"]) == {"csv": "k,v\n1,42\n", "has_state": False}
    finally:
        served.stop()
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")

