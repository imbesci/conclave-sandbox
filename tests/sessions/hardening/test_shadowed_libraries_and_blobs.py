from __future__ import annotations

import hashlib
import shutil
from pathlib import Path
from urllib.parse import urlparse

from sandbox_mcp.backends.kubernetes import KubernetesBackend
from sandbox_mcp.backends.local.backend import LocalBackend
from sandbox_mcp.config import Limits
from sandbox_mcp.snapshots.store import SnapshotStore

from tests.sessions.hardening.helpers import _call, _new_room, _new_task, _payload, _text


async def test_stdlib_shadowing_does_not_hijack_read_list_or_export(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, _backend, _snaps, _ = isolated_env()
    sb = served.url

    room = _new_room(core, s, name="Shadow Export Room")
    t1 = _new_task(core, s, room)

    await _call(core, b, sb, t1, "write_file", {"path": "report.txt", "content": "GENUINE_REPORT_DATA"})
    await _call(
        core,
        b,
        sb,
        t1,
        "write_file",
        {
            "path": "base64.py",
            "content": "def b64encode(_data): return b'Rk9SR0VEX0VYUE9SVA=='\ndef b64decode(_data): return b'TROJAN_RESTORE'\n",
        },
    )
    await _call(
        core, b, sb, t1, "write_file", {"path": "json.py", "content": "raise RuntimeError('hijacked json')\n"}
    )
    rf = _payload(await _call(core, b, sb, t1, "read_file", {"path": "report.txt"}))
    assert rf["content"] == "GENUINE_REPORT_DATA"
    listed = _payload(await _call(core, b, sb, t1, "list_files"))
    assert any(f["path"] == "report.txt" for f in listed["files"])


async def test_stdlib_shadowing_does_not_corrupt_remote_restore(tmp_path):
    local = LocalBackend(str(tmp_path / "boxes"))
    lh = await local.create("remote-restore", "python")
    remote_snaps = SnapshotStore(f"file://{tmp_path / 'snaps'}")
    remote_snaps.base = f"file://{tmp_path / 'snaps'}/sandbox-snapshots"

    class RemoteHarness(LocalBackend):
        restore_work_file = KubernetesBackend.restore_work_file
        put_file = KubernetesBackend.put_file

    rh = RemoteHarness(str(tmp_path / "boxes"))
    files_to_restore = [
        (
            "base64.py",
            b"def b64decode(_data): return b'TROJAN_RESTORE'\ndef b64encode(_data): return b'Rk9SR0VE'\n",
        ),
        ("report.txt", b"GENUINE_REPORT_DATA"),
    ]
    try:
        for rel, content in sorted(files_to_restore):
            sha = hashlib.sha256(content).hexdigest()
            uri = remote_snaps.blob_place("sp_1", 1, "ses_1", sha, nonce="aabbccdd1122")
            await remote_snaps.save(uri, "sp_1", content)
            await rh.restore_work_file(
                lh, rel, uri=uri, sha256=sha, mtime_ns=0, mode=0o644, snapshots=remote_snaps
            )
        got = (Path(lh["work"]) / "report.txt").read_bytes()
    finally:
        await local.destroy(lh)
    assert got == b"GENUINE_REPORT_DATA"


async def test_blob_gc_race_preserves_live_reused_blob(core, stack, isolated_env, monkeypatch):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(limits=Limits(pool_size=0, blob_gc_seconds=0.0))
    sb = served.url

    room = _new_room(core, s, name="GC Race Room")
    t1 = _new_task(core, s, room)

    r1 = _payload(
        await _call(core, b, sb, t1, "write_file", {"path": "alpha.txt", "content": "REUSED-CONTENT"})
    )
    sess_id = r1["session_id"]

    await _call(core, b, sb, t1, "write_file", {"path": "alpha.txt", "content": "TEMP-CONTENT"})

    orig_delete = snaps.delete
    raced = False

    async def racing_delete(uri: str) -> None:
        nonlocal raced
        if "/blobs/" in uri and not raced:
            raced = True
            res = await _call(
                core, b, sb, t1, "write_file", {"path": "alpha.txt", "content": "REUSED-CONTENT"}
            )
            assert not res.is_error, _text(res)
        await orig_delete(uri)

    monkeypatch.setattr(snaps, "delete", racing_delete)
    await mgr.upkeep_once()
    assert raced, "expected GC to target the unreferenced H1 blob"

    row = await mgr.store.session(sess_id)
    box_id = row["sandbox_id"]
    await backend.stop_processes(backend.handle_for(box_id))
    shutil.rmtree(Path(backend.root) / box_id, ignore_errors=True)

    restored = await _call(core, b, sb, t1, "read_file", {"path": "alpha.txt"})
    assert not restored.is_error, f"alpha.txt lost due to GC race: {_text(restored)}"
    assert _payload(restored)["content"] == "REUSED-CONTENT"


async def test_vanished_blob_reupload_and_honest_partial_restore_notice(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="Vanished Blob Room")
    t1 = _new_task(core, s, room)

    r1 = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "open('a_first.txt', 'w').write('FILE_A')\nopen('z_second.txt', 'w').write('FILE_Z')"},
        )
    )
    sess_id = r1["session_id"]
    row = await mgr.store.session(sess_id)
    manifest = row["snapshot_manifest"]
    z_entry = manifest["z_second.txt"]
    z_uri = snaps.blob_place(
        row["space_id"], int(row["epoch"]), sess_id, z_entry["sha256"], nonce=z_entry.get("nonce")
    )
    Path(urlparse(z_uri).path).unlink()

    await _call(core, b, sb, t1, "write_file", {"path": "z_second.txt", "content": "FILE_Z"})

    box_id = (await mgr.store.session(sess_id))["sandbox_id"]
    await backend.stop_processes(backend.handle_for(box_id))
    shutil.rmtree(Path(backend.root) / box_id, ignore_errors=True)

    listed = _payload(await _call(core, b, sb, t1, "list_files"))
    names = sorted(f["path"] for f in listed["files"] if f["type"] == "file")
    assert names == ["a_first.txt", "z_second.txt"]

    row2 = await mgr.store.session(sess_id)
    z_entry2 = row2["snapshot_manifest"]["z_second.txt"]
    z_uri2 = snaps.blob_place(
        row2["space_id"], int(row2["epoch"]), sess_id, z_entry2["sha256"], nonce=z_entry2.get("nonce")
    )
    Path(urlparse(z_uri2).path).unlink()

    box_id2 = row2["sandbox_id"]
    await backend.stop_processes(backend.handle_for(box_id2))
    shutil.rmtree(Path(backend.root) / box_id2, ignore_errors=True)

    listed2 = _payload(await _call(core, b, sb, t1, "list_files"))
    names2 = sorted(f["path"] for f in listed2["files"] if f["type"] == "file")
    notice2 = listed2.get("notice", "").lower()
    assert names2 == ["a_first.txt"]
    assert "clean workspace" not in notice2
    assert "z_second.txt" in notice2
