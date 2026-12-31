from __future__ import annotations

import asyncio
import contextlib
import json
from pathlib import Path
from urllib.parse import urlparse

import pytest
from sandbox_mcp.config import Limits

from tests.sessions.saving.helpers import _call, _force_kill_sandbox, _new_room, _new_task, _payload, _text


async def test_kill_mid_long_step_saves_completed_and_never_saves_half_written_file(
    core, stack, isolated_env
):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env(
        limits=Limits(pool_size=0, save_interval_seconds=0.35, save_settle_seconds=0.25)
    )
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    r1 = _payload(
        await _call(core, b, sb, t1, "write_file", {"path": "report.txt", "content": "complete-v1"})
    )
    sess_id = r1["session_id"]
    box_id = r1["sandbox_id"]
    seq_before = (await mgr.store.session(sess_id))["save_seq"]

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

    for _ in range(40):
        row = await mgr.store.session(sess_id)
        if row and int(row["save_seq"]) > seq_before:
            break
        await asyncio.sleep(0.15)
    else:
        pytest.fail("periodic mid-step save never committed part1.txt")

    await _force_kill_sandbox(backend, box_id)
    with contextlib.suppress(Exception):
        await asyncio.wait_for(step_task, timeout=15)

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


async def test_kill_between_blob_write_and_manifest_switch_keeps_consistent_prior_manifest(
    core, stack, isolated_env
):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env(limits=Limits(pool_size=0, blob_gc_seconds=0.0))
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    r1 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "open('a.txt', 'w').write('v1')\nopen('b.txt', 'w').write('keep')"},
        )
    )
    sess_id = r1["session_id"]
    box_id = r1["sandbox_id"]
    seq_v1 = (await mgr.store.session(sess_id))["save_seq"]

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
        {
            "code": "import os\nopen('a.txt', 'w').write('v2')\nopen('c.txt', 'w').write('new')\nos.remove('b.txt')"
        },
    )
    assert hook_fired, "before-commit hook did not run"
    assert r2.is_error or "crash" in _text(r2).lower()
    mgr._before_commit_hook = None

    row = await mgr.store.session(sess_id)
    assert int(row["save_seq"]) == seq_v1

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

    r1 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": "open('alpha.txt', 'w').write('payload-alpha-12345')\nopen('beta.txt', 'w').write('payload-beta-67890')"
            },
        )
    )
    sess_id = r1["session_id"]

    blob_uploads: list[str] = []
    orig_save_fd = snaps.save_fd

    async def counting_save_fd(uri, space, fd, **kw):
        blob_uploads.append(uri)
        return await orig_save_fd(uri, space, fd, **kw)

    monkeypatch.setattr(snaps, "save_fd", counting_save_fd)

    r2 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": "import os; os.makedirs('moved', exist_ok=True); os.rename('alpha.txt', 'moved/alpha2.txt'); os.remove('beta.txt')"
            },
        )
    )
    assert blob_uploads == [], f"rename should reuse existing blob without re-uploading, got {blob_uploads}"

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

    summary = await mgr.upkeep_once()
    assert len(summary["gc_blobs"]) == 1
    assert len(summary["gc_manifests"]) >= 1
    remaining_blobs = await mgr.store.all(
        "select sha256 from sandbox_object where session_id = %s and kind = 'blob'", sess_id
    )
    assert len(remaining_blobs) == 1

    r4 = _payload(
        await _call(core, b, sb, t1, "python", {"code": "import os; os.remove('moved/alpha2.txt')"})
    )
    await _force_kill_sandbox(backend, r4["sandbox_id"])
    listed = _payload(await _call(core, b, sb, t1, "list_files"))
    assert [f for f in listed["files"] if f["type"] == "file"] == []


async def test_storage_failure_retries_warns_keeps_sandbox_alive_and_recovers(
    core, stack, isolated_env, monkeypatch
):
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

    r1 = _payload(await _call(core, b, sb, t1, "write_file", {"path": "ok.txt", "content": "saved-ok"}))
    sess_id = r1["session_id"]
    box_id = r1["sandbox_id"]
    assert "save_warning" not in r1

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

    r2 = _payload(
        await _call(core, b, sb, t1, "write_file", {"path": "unsaved.txt", "content": "needs-save"})
    )
    assert attempts >= 3
    assert r2["save_state"] == "failed"
    assert "unsaved.txt" in r2["unsaved_files"]
    assert "unsaved.txt" in r2["save_warning"]

    row = await mgr.store.session(sess_id)
    assert row["save_state"] == "failed"
    assert "unsaved.txt" in row["unsaved_files"]
    assert "outage" in row["save_error"]

    await asyncio.sleep(0.1)
    up = await mgr.upkeep_once()
    assert sess_id not in up["stopped_idle"]
    row2 = await mgr.store.session(sess_id)
    assert row2["state"] == "idle" and row2["sandbox_id"] == box_id
    assert await backend.alive(backend.handle_for(box_id))

    monkeypatch.setattr(snaps, "save_fd", orig_save_fd)
    monkeypatch.setattr(snaps, "save", orig_save)
    r3 = _payload(
        await _call(core, b, sb, t1, "write_file", {"path": "recovered.txt", "content": "back-online"})
    )
    assert "save_warning" not in r3
    row3 = await mgr.store.session(sess_id)
    assert row3["save_state"] == "saved" and row3["unsaved_files"] == [] and row3["save_error"] == ""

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

    await asyncio.sleep(0.1)
    up2 = await mgr.upkeep_once()
    assert sess_id not in up2["stopped_idle"]
    assert (await mgr.store.session(sess_id))["sandbox_id"] == box_id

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
