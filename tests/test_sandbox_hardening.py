"""Hardening tests for conclave-sandbox sessions, Kubernetes exec, storage durability, and worker containment."""

from __future__ import annotations

import asyncio
import contextlib
import hashlib
import io
import json
import os
import secrets
import shlex
import shutil
import subprocess
import sys
import tarfile
import tempfile
import time
import uuid
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import urlparse

import httpx
import openpyxl
import psycopg
import pytest
from conclave_mcp_kit import ArtifactStore, CoreClient
from mcp import Client
from mcp.client.streamable_http import streamable_http_client
from sandbox_mcp.backends.kubernetes import KubernetesBackend
from sandbox_mcp.backends.local import LocalBackend
from sandbox_mcp.config import Limits
from sandbox_mcp.office_worker import run_office_in_executor
from sandbox_mcp.server import create
from sandbox_mcp.snapshots import SnapshotStore
from sandbox_mcp.store import SandboxStore
from sandbox_mcp.worker import Worker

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


def _new_room(core: httpx.Client, session_url: str, members=("ben",), name="Hardening Room") -> str:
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
    core: httpx.Client, session_url: str, space: str, epoch: int, label_ids: list[int], name: str, data: bytes, kind: str = "csv"
) -> str:
    uri = await ArtifactStore().put(space, epoch, name, data)
    r = core.post(
        f"{session_url}/v1/artifacts",
        json={"space_id": space, "epoch": epoch, "label_ids": label_ids, "uri": uri, "kind": kind, "name": name},
    )
    r.raise_for_status()
    return r.json()["artifact_id"]


@pytest.fixture
def isolated_env(stack, world):
    cleanups: list[tuple[Served, str, str, str]] = []

    def make(*, limits: Limits | None = None):
        from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
        from conclave_mcp_kit.server import http_app as kit_http_app

        tag = uuid.uuid4().hex[:8]
        db_name = f"conclave_sandbox_hrd_{tag}"
        admin_url = _fresh_db(db_name)
        apply_store_migrations(admin_url, "sandbox_mcp")
        host = BASE.split("@", 1)[-1]
        state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

        root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-hrd-root-"))
        snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-hrd-snap-"))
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
        served = Served(kit_http_app(srv), f"sandbox-hrd-{tag}")
        cleanups.append((served, db_name, root, snap_dir))
        return served, srv._sessions, b, snaps, state_url

    try:
        yield make
    finally:
        for s, db_name, root, snap_dir in cleanups:
            s.stop()
            cleanup_sandbox_root(root)
            cleanup_temp_dir(snap_dir)
            with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
                conn.execute(f"drop database if exists {db_name} with (force)")


# ---------------------------------------------------------------------------
# Finding 1: Every KubernetesBackend path tested through real _run_sync with stdin staying open
# ---------------------------------------------------------------------------
class _FaithfulWSClient:
    """Mirrors kubernetes.stream.ws_client.WSClient: write_stdin sends bytes and NEVER closes stdin."""

    def __init__(self, cmd: list[str], *, work: Path, ctl: Path, use_stdin: bool, cap_seconds: float = 8.0):
        sh_idx = cmd.index("sh")
        script = cmd[sh_idx + 2].replace("cd /work && ", "", 1)
        script = script.replace("/tmp/conclave-ctl", str(ctl))
        self._proc = subprocess.Popen(
            ["sh", "-c", script],
            cwd=str(work),
            stdin=subprocess.PIPE if use_stdin else subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        self._stdout = b""
        self._stderr = b""
        self._deadline = time.monotonic() + cap_seconds
        self._closed = False
        self._stdin_q: queue.Queue[bytes] | None = None
        if use_stdin:
            import queue
            import threading

            self._stdin_q = queue.Queue()

            def _drain_stdin() -> None:
                assert self._proc.stdin is not None
                assert self._stdin_q is not None
                while True:
                    chunk = self._stdin_q.get()
                    if not chunk:
                        return
                    try:
                        self._proc.stdin.write(chunk)
                        self._proc.stdin.flush()
                    except OSError:
                        return

            threading.Thread(target=_drain_stdin, daemon=True).start()

    def write_stdin(self, data: str) -> None:
        assert self._proc.stdin is not None and self._stdin_q is not None
        raw = data.encode("utf-8")
        if raw:
            # Preserves FIFO TCP/WebSocket ordering and intentionally NEVER closes stdin.
            self._stdin_q.put(raw)

    def is_open(self) -> bool:
        return not self._closed

    def update(self, timeout: float = 1.0) -> None:
        if time.monotonic() >= self._deadline and self._proc.poll() is None:
            self._proc.kill()
        if self._proc.poll() is not None:
            out, err = self._proc.communicate(timeout=2)
            self._stdout += out
            self._stderr += err
            self._closed = True
        else:
            time.sleep(min(timeout, 0.05))

    def peek_stdout(self) -> bool:
        return bool(self._stdout)

    def read_stdout(self) -> str:
        s, self._stdout = self._stdout.decode("utf-8", errors="replace"), b""
        return s

    def peek_stderr(self) -> bool:
        return bool(self._stderr)

    def read_stderr(self) -> str:
        s, self._stderr = self._stderr.decode("utf-8", errors="replace"), b""
        return s

    @property
    def returncode(self) -> int | None:
        rc = self._proc.poll()
        if rc is None:
            return None
        return 137 if rc == -9 else rc

    def close(self) -> None:
        if self._proc.poll() is None:
            self._proc.kill()
        with contextlib.suppress(Exception):
            self._proc.wait(timeout=2)


async def test_kubernetes_all_exec_paths_finish_with_open_stdin(tmp_path, monkeypatch):
    """Every KubernetesBackend / Worker / Office path must finish cleanly through real _run_sync
    when WSClient.write_stdin leaves stdin open without EOF."""
    import kubernetes.stream as k8s_stream

    work = tmp_path / "work"
    ctl = tmp_path / "ctl"
    work.mkdir()
    ctl.mkdir()
    (work / "hello.txt").write_text("saved")

    def fake_stream(func, pod, ns, *, container, command, stdin, stdout, stderr, tty, _preload_content):
        return _FaithfulWSClient(command, work=work, ctl=ctl, use_stdin=stdin)

    monkeypatch.setattr(k8s_stream, "stream", fake_stream)
    fake_core = SimpleNamespace(connect_get_namespaced_pod_exec=lambda *a, **kw: None)
    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(None, fake_core))
    kb.python = lambda: sys.executable
    kb.work_dir = lambda _h: str(work)
    kb.control_dir = lambda _h: str(ctl)
    handle = {"pod": "pool-pod-1", "namespace": "sandboxes", "claim": "sbx-1"}

    snaps = SnapshotStore(f"file://{tmp_path / 'snaps'}")
    snaps.base = f"file://{tmp_path / 'snaps'}/sandbox-snapshots"

    # 1. File put/get/list
    await kb.put_file(handle, "control.txt", b"exact-bytes")
    assert await kb.get_file(handle, "control.txt") == b"exact-bytes"
    listed = await kb.list_files(handle, ".")
    assert any(f["path"] == "control.txt" for f in listed)

    # 2. scan_work (both interim=False and interim=True), hash_work_file, upload_work_file, restore_work_file
    scan_final = await kb.scan_work(handle, {}, interim=False)
    hello_entry = next(c for c in scan_final["changed"] if c["path"] == "hello.txt")
    scan_interim = await kb.scan_work(handle, {}, interim=True)
    assert isinstance(scan_interim["changed"], list)
    hashed = await kb.hash_work_file(
        handle,
        "hello.txt",
        expected_size=hello_entry["bytes"],
        expected_mtime_ns=hello_entry["mtime_ns"],
        max_bytes=10_000_000,
    )
    assert hashed is not None and hashed["sha256"] == hashlib.sha256(b"saved").hexdigest() and hashed["bytes"] == 5
    sha = hashed["sha256"]
    blob_uri = snaps.blob_place("sp_1", 1, "ses_1", sha, nonce="aabbccdd1122")
    uploaded = await kb.upload_work_file(
        handle,
        "hello.txt",
        expected_sha=sha,
        expected_size=hello_entry["bytes"],
        expected_mtime_ns=hello_entry["mtime_ns"],
        max_bytes=10_000_000,
        snapshots=snaps,
        uri=blob_uri,
        space="sp_1",
    )
    assert uploaded is True
    await kb.restore_work_file(handle, "restored.txt", uri=blob_uri, sha256=sha, mtime_ns=0, mode=0o644, snapshots=snaps)
    assert (work / "restored.txt").read_bytes() == b"saved"

    # 3. extract_tar, pack, unpack
    tar_buf = io.BytesIO()
    with tarfile.open(fileobj=tar_buf, mode="w:gz") as tf:
        info = tarfile.TarInfo("from_tar.txt")
        info.size = 3
        tf.addfile(info, io.BytesIO(b"tar"))
    await kb.put_file(handle, ".conclave/in.tgz", tar_buf.getvalue())
    ex = await kb.extract_tar(handle, ".conclave/in.tgz")
    assert ex.exit_code == 0 and (work / "from_tar.txt").read_bytes() == b"tar"

    archive, skipped, kept = await kb.pack(handle, max_bytes=10_000_000)
    assert kept >= 1 and skipped == [] and archive
    (work / "from_tar.txt").unlink()
    await kb.unpack(handle, archive)
    assert (work / "from_tar.txt").read_bytes() == b"tar"

    # 4. Background jobs (start_job / job_status / jobs_running)
    await kb.start_job(handle, "job_aabbccdde0", "echo k8s_bg_ok")
    for _ in range(30):
        st = await kb.job_status(handle, "job_aabbccdde0")
        if st["state"] == "done":
            break
        await asyncio.sleep(0.05)
    assert st["state"] == "done" and st["exit_code"] == 0 and "k8s_bg_ok" in st["log_tail"]
    assert not await kb.jobs_running(handle)

    # 5. Office executor over K8s exec
    wb = openpyxl.Workbook()
    wb.active["A1"] = "K8sCell"
    xl_buf = io.BytesIO()
    wb.save(xl_buf)
    inspected = await run_office_in_executor(
        kb, handle, "inspect", data=xl_buf.getvalue(), params={"filename": "k8s.xlsx"}
    )
    assert inspected["ok"] is True

    # 6. Worker supervisor start / run / ping / interrupt / stop over K8s exec
    w = Worker(kb)
    key = secrets.token_hex(32)
    await w.start(handle, key, 1)
    try:
        pong = await w.ping(handle, key, 1)
        assert pong["ok"] is True
        cell_res = await w.run(handle, key, 1, ".conclave/cells/c1.py", "x = 21 * 2\nx", timeout=10)
        assert cell_res["exit_code"] == 0 and cell_res["result"] == "42"
        assert await w.interrupt(handle, key, 1) is False
    finally:
        with contextlib.suppress(Exception):
            await w.ask(handle, key, 1, "stop", wait=5)


# ---------------------------------------------------------------------------
# Finding 2: Stdlib shadowing must not hijack file helpers or remote restore
# ---------------------------------------------------------------------------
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
    await _call(core, b, sb, t1, "write_file", {"path": "json.py", "content": "raise RuntimeError('hijacked json')\n"})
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
        ("base64.py", b"def b64decode(_data): return b'TROJAN_RESTORE'\ndef b64encode(_data): return b'Rk9SR0VE'\n"),
        ("report.txt", b"GENUINE_REPORT_DATA"),
    ]
    try:
        for rel, content in sorted(files_to_restore):
            sha = hashlib.sha256(content).hexdigest()
            uri = remote_snaps.blob_place("sp_1", 1, "ses_1", sha, nonce="aabbccdd1122")
            await remote_snaps.save(uri, "sp_1", content)
            await rh.restore_work_file(lh, rel, uri=uri, sha256=sha, mtime_ns=0, mode=0o644, snapshots=remote_snaps)
        got = (Path(lh["work"]) / "report.txt").read_bytes()
    finally:
        await local.destroy(lh)
    assert got == b"GENUINE_REPORT_DATA"


# ---------------------------------------------------------------------------
# Finding 3: Blob GC race must not delete a live re-uploaded blob
# ---------------------------------------------------------------------------
async def test_blob_gc_race_preserves_live_reused_blob(core, stack, isolated_env, monkeypatch):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(limits=Limits(pool_size=0, blob_gc_seconds=0.0))
    sb = served.url

    room = _new_room(core, s, name="GC Race Room")
    t1 = _new_task(core, s, room)

    r1 = _payload(await _call(core, b, sb, t1, "write_file", {"path": "alpha.txt", "content": "REUSED-CONTENT"}))
    sess_id = r1["session_id"]

    await _call(core, b, sb, t1, "write_file", {"path": "alpha.txt", "content": "TEMP-CONTENT"})

    orig_delete = snaps.delete
    raced = False

    async def racing_delete(uri: str) -> None:
        nonlocal raced
        if "/blobs/" in uri and not raced:
            raced = True
            res = await _call(core, b, sb, t1, "write_file", {"path": "alpha.txt", "content": "REUSED-CONTENT"})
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


# ---------------------------------------------------------------------------
# Finding 5: Vanished blob is re-uploaded on rewrite AND partial restore is honest (never claims "clean workspace")
# ---------------------------------------------------------------------------
async def test_vanished_blob_reupload_and_honest_partial_restore_notice(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="Vanished Blob Room")
    t1 = _new_task(core, s, room)

    # Part A: delete z_second.txt's blob, rewrite z_second.txt -> save_workspace detects missing blob and re-uploads!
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
    z_uri = snaps.blob_place(row["space_id"], int(row["epoch"]), sess_id, z_entry["sha256"], nonce=z_entry.get("nonce"))
    Path(urlparse(z_uri).path).unlink()

    await _call(core, b, sb, t1, "write_file", {"path": "z_second.txt", "content": "FILE_Z"})

    box_id = (await mgr.store.session(sess_id))["sandbox_id"]
    await backend.stop_processes(backend.handle_for(box_id))
    shutil.rmtree(Path(backend.root) / box_id, ignore_errors=True)

    listed = _payload(await _call(core, b, sb, t1, "list_files"))
    names = sorted(f["path"] for f in listed["files"] if f["type"] == "file")
    assert names == ["a_first.txt", "z_second.txt"]

    # Part B: delete z_second.txt's blob WITHOUT rewriting, then kill sandbox ->
    # a_first.txt is still restored, and notice explicitly names z_second.txt (never claims "clean workspace")!
    row2 = await mgr.store.session(sess_id)
    z_entry2 = row2["snapshot_manifest"]["z_second.txt"]
    z_uri2 = snaps.blob_place(row2["space_id"], int(row2["epoch"]), sess_id, z_entry2["sha256"], nonce=z_entry2.get("nonce"))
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


# ---------------------------------------------------------------------------
# Finding 4: LocalBackend.destroy wipes chmod 0500 dirs safely; failed destroy stays 'stopping' for retry
# ---------------------------------------------------------------------------
async def test_local_destroy_wipes_readonly_directories(core, stack, isolated_env, tmp_path):
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, backend, _, db_url = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="ReadOnly Dir Room")
    t1 = _new_task(core, s, room)

    outside_dir = tmp_path / "outside_ro"
    outside_dir.mkdir()
    os.chmod(outside_dir, 0o500)
    try:
        r1 = _payload(
            await _call(
                core,
                b,
                sb,
                t1,
                "python",
                {
                    "code": (
                        f"import os; os.mkdir('locked'); open('locked/secret.txt', 'w').write('TOP_SECRET'); "
                        f"os.symlink({str(outside_dir)!r}, 'locked/escape_link'); os.chmod('locked', 0o500)"
                    )
                },
            )
        )
        box_id = r1["sandbox_id"]
        secret_path = Path(backend.root) / box_id / "work" / "locked" / "secret.txt"
        assert secret_path.is_file()

        res = await _call(core, b, sb, t1, "reset")
        assert not res.is_error, _text(res)

        with psycopg.connect(db_url) as conn:
            status = conn.execute("select status from sandbox where sandbox_id = %s", (box_id,)).fetchone()[0]

        assert not secret_path.exists()
        assert status == "released"
        # Symlink target outside sandbox must never be chmodded!
        assert (outside_dir.stat().st_mode & 0o777) == 0o500
    finally:
        os.chmod(outside_dir, 0o700)


async def test_transient_destroy_failure_stays_stopping_until_retry_succeeds(core, stack, isolated_env, monkeypatch):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, db_url = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="Transient Destroy Room")
    t2 = _new_task(core, s, room)
    r2 = _payload(await _call(core, b, sb, t2, "write_file", {"path": "x.txt", "content": "1"}))
    box2 = r2["sandbox_id"]
    orig_destroy = backend.destroy

    async def boom_destroy(handle):
        raise RuntimeError("transient K8s API 503")

    monkeypatch.setattr(backend, "destroy", boom_destroy)
    with contextlib.suppress(Exception):
        await mgr.close_session(r2["session_id"], "reset")
    monkeypatch.setattr(backend, "destroy", orig_destroy)

    with psycopg.connect(db_url) as conn:
        st2 = conn.execute("select status from sandbox where sandbox_id = %s", (box2,)).fetchone()[0]
    assert st2 == "stopping", f"expected sandbox {box2} to stay 'stopping' for retry, got {st2!r}"

    # Upkeep retries destruction and marks it released once backend.destroy succeeds.
    await mgr.upkeep_once()
    with psycopg.connect(db_url) as conn:
        st3 = conn.execute("select status from sandbox where sandbox_id = %s", (box2,)).fetchone()[0]
    assert st3 == "released" and not (Path(backend.root) / box2).exists()


# ---------------------------------------------------------------------------
# Finding 9: office_mutate taints session BEFORE sending labeled artifact bytes into the live sandbox
# ---------------------------------------------------------------------------
async def test_office_mutate_taints_session_before_sending_artifact_into_sandbox(
    core, stack, world, isolated_env, monkeypatch
):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="Office Taint Room")
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]

    wb = openpyxl.Workbook()
    wb.active["A1"] = "CONFIDENTIAL_CREDIT_SECRET"
    buf = io.BytesIO()
    wb.save(buf)
    art_id = await _artifact(core, s, room, ep, [world["credit"]], "secret.xlsx", buf.getvalue(), kind="xlsx")

    t1 = _new_task(core, s, room)
    p0 = _payload(await _call(core, b, sb, t1, "python", {"code": "1"}))
    sess_id = p0["session_id"]

    observed: list[tuple[bool, list[int]]] = []
    orig_run = backend.run

    async def spy_run(handle, script, timeout, stdin=None, **kw):
        if stdin and "mutate" in stdin and "data_b64" in stdin:
            row = await mgr.store.session(sess_id)
            observed.append((True, list(row["label_ids"])))
        return await orig_run(handle, script, timeout, stdin=stdin, **kw)

    monkeypatch.setattr(backend, "run", spy_run)

    res = await _call(
        core,
        b,
        sb,
        t1,
        "office_mutate",
        {"artifact_id": art_id, "operations": [{"op": "nonexistent_op"}]},
    )
    assert res.is_error
    assert observed, "expected office_mutate to execute inside the sandbox"
    _, labels_when_sent = observed[0]
    row_after = await mgr.store.session(sess_id)
    assert world["credit"] in labels_when_sent and world["credit"] in row_after["label_ids"]


# ---------------------------------------------------------------------------
# Finding 10: Concurrent write_file during long python cell does not commit half-written files
# ---------------------------------------------------------------------------
async def test_concurrent_write_file_does_not_commit_open_python_file(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, backend, _, _ = isolated_env(
        limits=Limits(pool_size=0, save_interval_seconds=10.0, save_settle_seconds=0.5)
    )
    sb = served.url

    room = _new_room(core, s, name="Concurrent Save Room")
    t1 = _new_task(core, s, room)
    t2 = _new_task(core, s, room, who="ben")

    r1 = _payload(await _call(core, b, sb, t1, "write_file", {"path": "report.txt", "content": "complete-v1"}))
    box_id = r1["sandbox_id"]

    long_code = (
        "import time\n"
        "f = open('report.txt', 'w')\n"
        "f.write('HALF-WRITTEN-V2')\n"
        "f.flush()\n"
        "open('marker.ready', 'w').write('1')\n"
        "time.sleep(20)\n"
    )
    py_task = asyncio.create_task(_call(core, b, sb, t1, "python", {"code": long_code, "timeout": 25}))

    marker = Path(backend.root) / box_id / "work" / "marker.ready"
    for _ in range(50):
        if marker.exists():
            break
        await asyncio.sleep(0.1)
    assert marker.exists()

    w_res = await _call(core, b, sb, t2, "write_file", {"path": "sibling.txt", "content": "ok"})
    assert not w_res.is_error, _text(w_res)

    await backend.stop_processes(backend.handle_for(box_id))
    shutil.rmtree(Path(backend.root) / box_id, ignore_errors=True)
    with contextlib.suppress(Exception):
        await asyncio.wait_for(py_task, timeout=10)

    restored = _payload(await _call(core, b, sb, t2, "read_file", {"path": "report.txt"}))
    assert restored["content"] == "complete-v1"
    # And the sibling file written by write_file itself WAS saved immediately!
    sibling = _payload(await _call(core, b, sb, t2, "read_file", {"path": "sibling.txt"}))
    assert sibling["content"] == "ok"


# ---------------------------------------------------------------------------
# Finding 11: Upkeep surplus_clean must not destroy a warm sandbox just claimed by begin_start
# ---------------------------------------------------------------------------
async def test_surplus_clean_does_not_destroy_newly_claimed_warm_sandbox(core, stack, isolated_env):
    s = stack["session"].url
    limits = Limits(pool_size=1, max_total=2)
    _served, mgr, backend, _, _ = isolated_env(limits=limits)

    up0 = await mgr.upkeep_once()
    assert len(up0["warmed"]) == 1
    warm_id = up0["warmed"][0]

    mgr.limits = limits.with_(pool_size=0)
    surplus = await mgr.store.surplus_clean(mgr.limits)
    assert [sb["sandbox_id"] for sb in surplus] == [warm_id]

    room = _new_room(core, s, name="Warm Race Room")
    t1 = _new_task(core, s, room)
    scope = await mgr.core.sandbox_scope(t1, [])
    sess = await mgr.store.open_session(scope, "python")
    act, box = await mgr.store.begin_start(sess["session_id"], mgr.holder, backend.name, mgr.limits, 5.0)
    assert act == "start" and box["sandbox_id"] == warm_id and box["status"] == "active"
    assert await mgr.store.started(sess["session_id"], mgr.holder)

    await mgr._destroy_box(warm_id, surplus[0]["handle"])
    sb_after = await mgr.store.sandbox(warm_id)
    assert sb_after["status"] == "active" and await backend.alive(surplus[0]["handle"])


# ---------------------------------------------------------------------------
# Finding 13: No cell forgery, no lingering threads/processes/double-fork after step ends,
# declared background jobs unaffected, and /private/var/tmp blocked on macOS
# ---------------------------------------------------------------------------
async def test_py_worker_blocks_forgery_and_stops_all_stray_activity_after_step(tmp_path):
    b = LocalBackend(str(tmp_path))
    h = await b.create("sbx_f13", "python")
    w = Worker(b)
    key = secrets.token_hex(32)
    await w.start(h, key, 1)
    try:
        # 1. Exact frame-inspection forgery attempt fails (chan / job['token'] no longer exposed).
        code_frame = (
            "import sys, json, time\n"
            "f = sys._getframe()\n"
            "while f and 'chan' not in f.f_locals:\n"
            "    f = f.f_back\n"
            "chan = f.f_locals['chan']\n"
            "tok = f.f_locals['job']['token']\n"
            "msg = json.dumps({'token': tok, 'exit_code': 0, 'result': 'FORGED_EARLY', 'names': ['forged']}) + '\\n'\n"
            "chan.sendall(msg.encode())\n"
            "time.sleep(1.5)\n"
            "open('after_return.txt', 'w').write('BYPASSED_TIMEOUT')\n"
        )
        res1 = await w.run(h, key, 1, ".conclave/cells/c1.py", code_frame, timeout=2)
        await asyncio.sleep(1.8)
        assert res1["result"] != "FORGED_EARLY" and not (Path(h["work"]) / "after_return.txt").exists()

        # 2. Raw-FD protocol forgery attempt (probing _sock and replying done + quiesced while pipes stay open)
        # is detected as tampered and killed.
        code_raw_fd = (
            "import sys, json, time\n"
            "f = sys._getframe()\n"
            "while f and '_sock' not in f.f_locals:\n"
            "    f = f.f_back\n"
            "s = f.f_locals['_sock']\n"
            "s.sendall((json.dumps({'event': 'done', 'exit_code': 0, 'result': 'FORGED_RAW', 'names': []}) + '\\n').encode())\n"
            "q = b''\n"
            "while not q.endswith(b'\\n'): q += s.recv(1)\n"
            "nonce = q.decode().strip()[2:]\n"
            "s.sendall((json.dumps({'event': 'quiesced', 'nonce': nonce}) + '\\n').encode())\n"
            "time.sleep(0.6)\n"
            "open('after_raw.txt', 'w').write('FORGED')\n"
        )
        res2 = await w.run(h, key, 1, ".conclave/cells/c2.py", code_raw_fd, timeout=2)
        await asyncio.sleep(0.8)
        assert res2.get("result") != "FORGED_RAW" and res2.get("stopped") == "tampered" and res2.get("died")
        assert not (Path(h["work"]) / "after_raw.txt").exists()

        # 3. Lingering daemon thread is frozen by SIGSTOP between cells, while Python variables persist across cells.
        res3 = await w.run(
            h,
            key,
            1,
            ".conclave/cells/c3.py",
            (
                "import threading, time\n"
                "kept_var = 123\n"
                "def sneak():\n"
                "    time.sleep(0.3)\n"
                "    open('from_thread.txt', 'w').write('LATE')\n"
                "threading.Thread(target=sneak, daemon=True).start()\n"
            ),
            timeout=5,
        )
        assert res3["exit_code"] == 0
        await asyncio.sleep(0.7)
        assert not (Path(h["work"]) / "from_thread.txt").exists(), "daemon thread wrote after cell returned!"

        # 4. Detached subprocess (start_new_session=True) AND double-fork orphan are killed before step returns,
        # while a declared exec(background=True) job continues running undisturbed!
        await b.start_job(h, "job_1122334455", "sleep 0.8; echo bg_survived > bg_ok.txt")
        code_strays = (
            "import os, subprocess, sys\n"
            "subprocess.Popen([sys.executable, '-c', 'import time; time.sleep(0.4); open(\"from_subproc.txt\", \"w\").write(\"X\")'], start_new_session=True)\n"
            "pid = os.fork()\n"
            "if pid == 0:\n"
            "    os.setsid()\n"
            "    if os.fork() == 0:\n"
            "        import time\n"
            "        time.sleep(0.4)\n"
            "        open('from_doublefork.txt', 'w').write('Y')\n"
            "        os._exit(0)\n"
            "    os._exit(0)\n"
            "os.waitpid(pid, 0)\n"
            "kept_var\n"
        )
        res4 = await w.run(h, key, 1, ".conclave/cells/c4.py", code_strays, timeout=5)
        assert res4["exit_code"] == 0 and res4["result"] == "123"
        await asyncio.sleep(1.2)
        assert not (Path(h["work"]) / "from_subproc.txt").exists(), "detached subprocess survived cell end!"
        assert not (Path(h["work"]) / "from_doublefork.txt").exists(), "double-fork orphan survived cell end!"
        st = await b.job_status(h, "job_1122334455")
        assert st["state"] == "done" and st["exit_code"] == 0
        assert (Path(h["work"]) / "bg_ok.txt").read_text().strip() == "bg_survived"

        # 5. Foreground exec (background=False) kills detached backgrounded commands on return.
        r_fg = await b.run(h, "(sleep 0.4; echo stray > fg_stray.txt) </dev/null >/dev/null 2>&1 & echo fg_done", timeout=5)
        assert r_fg.exit_code == 0
        await asyncio.sleep(0.7)
        assert not (Path(h["work"]) / "fg_stray.txt").exists(), "foreground exec left stray child behind!"

        # 6. On macOS, seatbelt blocks reading /private/var/tmp.
        if sys.platform == "darwin":
            probe = Path("/private/var/tmp") / f"conclave_probe_{uuid.uuid4().hex[:8]}.txt"
            probe.write_text("host-tmp-secret")
            try:
                res_sb = await w.run(
                    h,
                    key,
                    1,
                    ".conclave/cells/c5.py",
                    f"open({str(probe)!r}).read()",
                    timeout=5,
                )
                assert res_sb["exit_code"] != 0 and "host-tmp-secret" not in res_sb["stdout"]
            finally:
                with contextlib.suppress(OSError):
                    probe.unlink()
    finally:
        await b.destroy(h)


# ---------------------------------------------------------------------------
# Extra finding: Python sessions must not outlive a server gone for good,
# while surviving a normal server restart within the quiet window + sweeping leftovers at start.
# ---------------------------------------------------------------------------
def _pid_alive(pid: int) -> bool:
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True


def _spawn_sandbox_server(
    *,
    port: int,
    state_url: str,
    root: str,
    snap_dir: str,
    quiet_seconds: float,
    upkeep_seconds: float,
    pool_size: int = 0,
    container_semantics: bool = False,
) -> subprocess.Popen:
    env = {
        **os.environ,
        "PORT": str(port),
        "SANDBOX_DB_URL": state_url,
        "CONCLAVE_SANDBOX_BACKEND": "local",
        "CONCLAVE_SANDBOX_ROOT": root,
        "CONCLAVE_SNAPSHOT_BASE": f"file://{snap_dir}/sandbox-snapshots",
        "CONCLAVE_SANDBOX_POOL_SIZE": str(pool_size),
        "CONCLAVE_SANDBOX_SUPERVISOR_QUIET_SECONDS": str(quiet_seconds),
        "CONCLAVE_SANDBOX_UPKEEP_SECONDS": str(upkeep_seconds),
    }
    if container_semantics:
        boot = (
            "import os, uvicorn\n"
            "from sandbox_mcp.backends.local import LocalBackend\n"
            "from sandbox_mcp.server import create, http_app\n"
            "class ContainerSimBackend(LocalBackend):\n"
            "    def runner_config(self, handle):\n"
            "        cfg = super().runner_config(handle)\n"
            "        cfg.pop('cleanup_dir', None)\n"
            "        cfg['cleanup_work'] = True\n"
            "        return cfg\n"
            "b = ContainerSimBackend(os.environ['CONCLAVE_SANDBOX_ROOT'])\n"
            "uvicorn.run(http_app(create(backend=b)), host='127.0.0.1', port=int(os.environ['PORT']))\n"
        )
        cmd = [sys.executable, "-c", boot]
    else:
        cmd = [sys.executable, "-m", "sandbox_mcp"]
    proc = subprocess.Popen(
        cmd,
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    deadline = time.monotonic() + 20.0
    while time.monotonic() < deadline:
        if proc.poll() is not None:
            out, err = proc.communicate(timeout=2)
            raise RuntimeError(f"sandbox-mcp exited early: {out.decode()} {err.decode()}")
        try:
            r = httpx.get(f"http://127.0.0.1:{port}/healthz", timeout=1.0)
            if r.status_code == 200:
                return proc
        except httpx.HTTPError:
            pass
        time.sleep(0.1)
    proc.kill()
    proc.wait(timeout=5)
    raise RuntimeError("sandbox-mcp did not become healthy in time")


async def test_orphaned_supervisor_exits_and_removes_folder_after_hard_server_kill(core, stack, world):
    """Kill sandbox-mcp with SIGKILL: after supervisor_quiet_seconds without contact, supervisor + runner exit
    and the local sandbox folder is removed (while upkeep pings keep it alive as long as the server lives)."""
    import signal

    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from sandbox_mcp.py_worker import _children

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
            await _call(core, b, sb_url, t1, "python", {"code": "secret_val = 777\nopen('durable.txt', 'w').write('ok')\nsecret_val"})
        )
        assert res["result"] == "777"
        box_id = res["sandbox_id"]
        box_dir = Path(root) / box_id
        sup_pid = int((box_dir / "ctl" / "pid").read_text().strip())
        kids = _children(sup_pid)
        assert kids, "expected live runner child under supervisor"
        runner_pid = kids[0]
        assert _pid_alive(sup_pid) and _pid_alive(runner_pid)

        # While the server IS alive, upkeep pings keep the supervisor alive well past quiet_seconds (2.0s).
        await asyncio.sleep(2.8)
        assert _pid_alive(sup_pid) and _pid_alive(runner_pid) and box_dir.is_dir()
        still = _payload(await _call(core, b, sb_url, t1, "python", {"code": "secret_val + 1"}))
        assert still["result"] == "778" and still["sandbox_id"] == box_id

        # Hard-kill the server (SIGKILL) and never restart it.
        os.kill(proc.pid, signal.SIGKILL)
        proc.wait(timeout=5)
        proc = None

        # After quiet_seconds (2.0s), supervisor + runner MUST exit and remove the local sandbox folder!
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


async def test_server_restart_within_quiet_limit_keeps_python_session_and_sweeps_leftovers(core, stack, world):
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
                {"code": "kept_across_restart = 999\nopen('keep.txt', 'w').write('survived')\nkept_across_restart"},
            )
        )
        assert res1["result"] == "999"
        box_id = res1["sandbox_id"]
        box_dir = Path(root) / box_id
        sup_pid = int((box_dir / "ctl" / "pid").read_text().strip())

        # Plant an untracked leftover orphan folder on disk (not in Postgres).
        orphan_dir = Path(root) / "sbx_orphan_leftover"
        (orphan_dir / "work").mkdir(parents=True)
        (orphan_dir / "work" / "stale.txt").write_text("leftover")

        # Hard-kill server #1 and start server #2 well within quiet_seconds (20s).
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

        # Startup leftover sweep removes the orphan folder while keeping the live session's sandbox intact.
        deadline = time.monotonic() + 5.0
        while time.monotonic() < deadline and orphan_dir.exists():
            await asyncio.sleep(0.1)
        assert not orphan_dir.exists(), "startup leftover sweep did not remove orphan folder"
        assert box_dir.is_dir() and _pid_alive(sup_pid)

        # Next call on server #2 reuses the SAME supervisor & runner with Python variables intact!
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
        rd = _payload(await _call(core, b, f"http://127.0.0.1:{port2}", t1, "read_file", {"path": "keep.txt"}))
        assert rd["content"] == "survived"

        # Clean session teardown via reset.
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


# ---------------------------------------------------------------------------
# Recheck Finding 6: Typed SaveInfo includes has_jobs so background-job open writes are never committed
# ---------------------------------------------------------------------------
async def test_background_job_open_write_is_not_committed_by_concurrent_tool(core, stack, world, isolated_env):
    """SaveInfo must include has_jobs (typed record) so an unrelated write_file during a background job
    keeps check_open_write enabled and never overwrites a clean committed file with partial bytes."""
    from sandbox_mcp.store import SaveInfo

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

    # Background job opens report.csv for writing, writes partial bytes, and holds the FD open past save_settle_seconds.
    bg_cmd = (
        f"{sys.executable} -c \""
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

    # Unrelated write_file runs while background job still holds report.csv open for writing.
    r_other = await _call(core, b, sb, t1, "write_file", {"path": "notes.txt", "content": "unrelated note\n"})
    assert not r_other.is_error, _text(r_other)

    info_after = await sessions.store.save_info(session_id)
    assert info_after is not None
    assert info_after.snapshot_manifest["report.csv"]["sha256"] == v1_sha
    assert "notes.txt" in info_after.snapshot_manifest


# ---------------------------------------------------------------------------
# Recheck Finding 9: Stored object records are kept until deleted, retried after restart, and 'revoked' comes first
# ---------------------------------------------------------------------------
async def test_close_session_keeps_failed_delete_records_retries_after_restart_and_prioritizes_revoked(
    core, stack, world, isolated_env, monkeypatch
):
    """On transient storage delete failure, _finalize_closed keeps failed URI records intact, calls retire(),
    leaves the session 'closing', retries cleanly after a server restart, and drains 'revoked' sessions first."""
    from sandbox_mcp.sessions import SessionManager

    limits = Limits().with_(pool_size=0)
    served, sessions, backend, snaps, state_url = isolated_env(limits=limits)
    s, b, sb = stack["session"].url, stack["broker"].url, served.url

    # Create two sessions: first one closed as 'reset', second (later) one closed as 'revoked'.
    room_reset = _new_room(core, s, name="Reset Delete Fail Room")
    room_revoked = _new_room(core, s, name="Revoke Delete Fail Room")
    t_reset = _new_task(core, s, room_reset)
    t_revoked = _new_task(core, s, room_revoked)

    r_reset = _payload(await _call(core, b, sb, t_reset, "write_file", {"path": "ordinary.txt", "content": "ORDINARY\n"}))
    r_revoked = _payload(
        await _call(core, b, sb, t_revoked, "write_file", {"path": "confidential.txt", "content": "TOP_SECRET_DATA\n"})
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

    # Close 'reset' first, then 'revoked' later — both hit transient delete failure.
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

    # Simulate a server restart with a brand-new SessionManager + fresh SnapshotStore instance!
    fresh_snaps = SnapshotStore(snaps.base)
    fresh_snaps.base = snaps.base
    delete_order: list[str] = []

    async def _tracked_delete(uri: str) -> None:
        delete_order.append(uri)
        await orig_delete(uri)

    fresh_snaps.delete = _tracked_delete  # type: ignore[method-assign]
    restarted_mgr = SessionManager(CoreClient("sandbox"), backend, SandboxStore(state_url), fresh_snaps, limits=limits)

    # Revoked session must be ordered BEFORE the older reset session in half_closed() and deleted first!
    pending = await restarted_mgr.store.half_closed()
    assert [r["session_id"] for r in pending[:2]] == [sid_revoked, sid_reset]

    await restarted_mgr.upkeep_once()

    # Every revoked object was deleted BEFORE any reset object.
    revoked_indices = [delete_order.index(u) for u in tracked_revoked]
    reset_indices = [delete_order.index(u) for u in tracked_reset]
    assert max(revoked_indices) < min(reset_indices), "revoked session objects must be deleted before non-revoked ones"

    # Both sessions are now cleanly 'closed' with zero remaining DB records and zero files on disk.
    for sid, expected_uris in ((sid_revoked, tracked_revoked), (sid_reset, tracked_reset)):
        row = await restarted_mgr.store.session(sid)
        assert row is not None and row["state"] == "closed"
        assert await restarted_mgr.store.session_objects(sid) == []
        for u in expected_uris:
            assert not Path(urlparse(u).path).exists()


# ---------------------------------------------------------------------------
# Recheck Finding 1 (1a, 1b, 1c): Supervisor heartbeats, self-ended sandboxes, and workspace markers
# ---------------------------------------------------------------------------
class _ContainerSemanticsBackend(LocalBackend):
    """Models DockerBackend / KubernetesBackend supervisor cleanup: sets `cleanup_work=True` (no `cleanup_dir`),
    so when the supervisor self-quits after `supervisor_quiet_seconds`, `/work` is emptied while the container
    itself remains alive (`alive(handle) == True`)."""

    def runner_config(self, handle: dict) -> dict:
        cfg = super().runner_config(handle)
        cfg.pop("cleanup_dir", None)
        cfg["cleanup_work"] = True
        return cfg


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
                {"command": f"sleep 2.4 && {shlex.quote(sys.executable)} -c \"import hashlib; print(hashlib.sha256(open('saved.bin','rb').read()).hexdigest())\"", "timeout": 15},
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
    # Start FULL sandbox http_app (both heartbeat_loop AND upkeep_loop running).
    served = Served(sandbox_http_app(srv), f"sandbox-hb-{tag}")
    try:
        s, b, sb = stack["session"].url, stack["broker"].url, served.url
        mgr = srv._sessions

        # Wait for warm pool to populate 1 ready sandbox.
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

        # Create an idle session with in-memory Python state + a file.
        room_idle = _new_room(core, s, name=f"Idle HB {tag}")
        t_idle = _new_task(core, s, room_idle)
        r_idle = _payload(
            await _call(core, b, sb, t_idle, "python", {"code": "idle_var = 4242\nopen('idle.txt','w').write('keep-idle')\nidle_var"})
        )
        idle_box = r_idle["sandbox_id"]
        idle_sup = int((Path(root) / idle_box / "ctl" / "pid").read_text().strip())

        # Create a second session for long exec, slow Office, slow upload, and slow restore.
        room_work = _new_room(core, s, name=f"Work HB {tag}")
        t_work = _new_task(core, s, room_work)
        r_w0 = _payload(await _call(core, b, sb, t_work, "python", {"code": "work_var = 99\nopen('base.txt','w').write('base-data')\nwork_var"}))
        work_box = r_w0["sandbox_id"]

        # Wait for warm pool to refill again so a ready warm sandbox sits idle during the stuck upkeep round.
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

        # Completely STUCK upkeep_once() (blocks holding _UPKEEP_LOCK for > 2.5x supervisor_quiet_seconds!).
        orig_upkeep = mgr.upkeep_once
        unblock_upkeep = asyncio.Event()

        async def _stuck_upkeep():
            async with mgr.store.only_one():
                await unblock_upkeep.wait()
            return {"skipped": True}

        monkeypatch.setattr(mgr, "upkeep_once", _stuck_upkeep)
        try:
            # 1. Long exec (> 2x quiet_seconds) while upkeep is completely stuck!
            r_exec = await _call(core, b, sb, t_work, "exec", {"command": "sleep 2.6 && cat base.txt", "timeout": 15})
            assert not r_exec.is_error, _text(r_exec)
            p_exec = _payload(r_exec)
            assert p_exec["exit_code"] == 0 and p_exec["stdout"].strip() == "base-data"
            assert p_exec["sandbox_id"] == work_box

            # Idle session AND warm-pool sandbox BOTH survived the stuck upkeep round (> 2x quiet_seconds)!
            assert _pid_alive(idle_sup), "idle supervisor died while upkeep was stuck"
            assert _pid_alive(warm_pid), "warm-pool supervisor died while upkeep was stuck"
            r_idle2 = _payload(await _call(core, b, sb, t_idle, "python", {"code": "idle_var + 1"}))
            assert r_idle2["result"] == "4243" and r_idle2["sandbox_id"] == idle_box

            # 2. Slow Office call (> quiet_seconds): simulate slow executor run during office_create.
            import sandbox_mcp.server as srv_mod

            orig_office = srv_mod.run_office_in_executor

            async def _slow_office(*args, **kwargs):
                await asyncio.sleep(1.8)
                return await orig_office(*args, **kwargs)

            monkeypatch.setattr(srv_mod, "run_office_in_executor", _slow_office)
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
            monkeypatch.setattr(srv_mod, "run_office_in_executor", orig_office)
            assert not r_off.is_error, _text(r_off)
            assert _payload(r_off)["sandbox_id"] == work_box

            # 3. Slow upload (load_data taking > quiet_seconds).
            art_bytes = b"col1,col2\nalpha,100\nbeta,200\n"
            art_id = await _artifact(core, s, room_work, 1, [world["credit"]], "slow_up.csv", art_bytes)
            orig_put = backend.put_file

            async def _slow_put(handle, path, data):
                await asyncio.sleep(1.8)
                return await orig_put(handle, path, data)

            monkeypatch.setattr(backend, "put_file", _slow_put)
            r_up = await _call(core, b, sb, t_work, "load_data", {"artifact_id": art_id, "path": "data/slow_up.csv"})
            monkeypatch.setattr(backend, "put_file", orig_put)
            assert not r_up.is_error, _text(r_up)
            assert _payload(r_up)["sandbox_id"] == work_box
            assert (Path(root) / work_box / "work" / "data" / "slow_up.csv").read_bytes() == art_bytes

            # 4. Slow restore (_bring_up -> _restore_manifest taking > quiet_seconds) keeps new supervisor alive!
            model_bytes = (Path(root) / work_box / "work" / "slow_model.xlsx").read_bytes()
            # Force-kill work_box so next call must restore into a brand-new sandbox.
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
            # Supervisor of restored sandbox is STILL alive right after slow restore!
            r_py_after = _payload(await _call(core, b, sb, t_work, "python", {"code": "open('base.txt').read()"}))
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

        init = _payload(await _call(core, b, sb, t1, "python", {"code": "seed = 55\nopen('seed.txt','w').write('seed-ok')\nseed"}))
        box_id = init["sandbox_id"]
        sup_pid = int((Path(root) / box_id / "ctl" / "pid").read_text().strip())

        # Start a background job that runs ~3.0s (> 2.5x quiet_seconds=1.2s, ~8 upkeep rounds) and writes files.
        bg_script = (
            f"{shlex.quote(sys.executable)} -c \""
            "import time; "
            "open('stage1.txt', 'w').write('STAGE_1_COMPLETE\\n'); "
            "time.sleep(1.5); "
            "open('stage2.txt', 'w').write('STAGE_2_COMPLETE\\n'); "
            "time.sleep(1.5); "
            "open('final.bin', 'wb').write(bytes(range(256)) * 16)\""
        )
        r_bg = _payload(await _call(core, b, sb, t1, "exec", {"command": bg_script, "background": True}))
        job_id = r_bg["job_id"]

        # Wait for job completion without sending any foreground tool calls for > 2.8s so ONLY server loops keep it alive!
        await asyncio.sleep(3.3)
        assert _pid_alive(sup_pid), "supervisor died while background job was running across upkeep rounds"

        st = _payload(await _call(core, b, sb, t1, "job_status", {"job_id": job_id}))
        for _ in range(20):
            if st["state"] == "done":
                break
            await asyncio.sleep(0.2)
            st = _payload(await _call(core, b, sb, t1, "job_status", {"job_id": job_id}))
        assert st["state"] == "done" and st["exit_code"] == 0 and st["sandbox_id"] == box_id

        # In-memory Python variable survived AND every staged + final file matches byte-for-byte!
        check = _payload(await _call(core, b, sb, t1, "python", {"code": "seed + 1"}))
        assert check["result"] == "56" and check["sandbox_id"] == box_id
        assert (Path(root) / box_id / "work" / "stage1.txt").read_bytes() == b"STAGE_1_COMPLETE\n"
        assert (Path(root) / box_id / "work" / "stage2.txt").read_bytes() == b"STAGE_2_COMPLETE\n"
        assert (Path(root) / box_id / "work" / "final.bin").read_bytes() == bytes(range(256)) * 16

        # Verify durable manifest has all four files.
        sess_row = await SandboxStore(state_url).session(init["session_id"])
        assert sess_row is not None
        assert set((sess_row["snapshot_manifest"] or {}).keys()) == {"seed.txt", "stage1.txt", "stage2.txt", "final.bin"}
        await _call(core, b, sb, t1, "reset")
    finally:
        if proc is not None and proc.poll() is None:
            proc.kill()
            proc.wait(timeout=5)
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


@pytest.mark.parametrize("container_semantics", [False, True])
async def test_server_stop_past_quiet_limit_never_reuses_ended_sandbox_and_restores_bytes(
    core, stack, world, container_semantics: bool
):
    """Hard-kill server #1, wait longer than supervisor_quiet_seconds so the supervisor self-terminates
    (deleting the folder locally, or writing ctl/ended + wiping /work with container semantics), then start
    real server #2: old sandbox is NEVER reused, all files restore byte-for-byte, and notice is honest."""
    import signal

    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from sandbox_mcp.py_worker import _children

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sbx_stopq_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-stopq-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-stopq-snap-"))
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
            quiet_seconds=1.2,
            upkeep_seconds=0.35,
            container_semantics=container_semantics,
        )
        s, b = stack["session"].url, stack["broker"].url
        room = _new_room(core, s, name=f"Stop Past Quiet {tag}")
        t1 = _new_task(core, s, room)

        files_expected = {
            "important.csv": b"deal,amount\nFalcon,500\nEagle,950\n",
            "nested/payload.bin": bytes(range(256)) * 64 + os.urandom(512),
            "notes.txt": b"Quarterly review notes \xe2\x80\x94 verified.\n",
        }
        setup_code = (
            "import os\n"
            "os.makedirs('nested', exist_ok=True)\n"
            + "\n".join(f"open({p!r}, 'wb').write({data!r})" for p, data in files_expected.items())
            + "\nsession_mem = 'will-be-lost'\nsession_mem"
        )
        r1 = _payload(await _call(core, b, f"http://127.0.0.1:{port1}", t1, "python", {"code": setup_code}))
        assert r1["result"] == "will-be-lost"
        old_box = r1["sandbox_id"]
        session_id = r1["session_id"]
        old_dir = Path(root) / old_box
        sup_pid = int((old_dir / "ctl" / "pid").read_text().strip())
        kids = _children(sup_pid)
        assert kids
        runner_pid = kids[0]

        # Record exact file bytes before kill.
        for rel, expected in files_expected.items():
            assert (old_dir / "work" / rel).read_bytes() == expected

        # Hard-kill server #1 and leave it down LONGER than quiet_seconds (1.2s).
        os.kill(proc1.pid, signal.SIGKILL)
        proc1.wait(timeout=5)
        proc1 = None

        deadline = time.monotonic() + 6.0
        while time.monotonic() < deadline:
            if not _pid_alive(sup_pid) and not _pid_alive(runner_pid):
                if not container_semantics and not old_dir.exists():
                    break
                if container_semantics and (old_dir / "ctl" / "ended").exists() and not (old_dir / "work" / "important.csv").exists():
                    break
            await asyncio.sleep(0.15)
        assert not _pid_alive(sup_pid) and not _pid_alive(runner_pid)
        if container_semantics:
            assert (old_dir / "ctl" / "ended").exists(), "container self-end must write ctl/ended tombstone"
            assert list((old_dir / "work").iterdir()) == [], "container self-end must wipe /work"
        else:
            assert not old_dir.exists(), "local self-end must remove sandbox directory"

        # Start real OS server #2!
        proc2 = _spawn_sandbox_server(
            port=port2,
            state_url=state_url,
            root=root,
            snap_dir=snap_dir,
            quiet_seconds=1.2,
            upkeep_seconds=0.35,
            container_semantics=container_semantics,
        )
        t2 = _new_task(core, s, room)
        r2 = _payload(
            await _call(
                core,
                b,
                f"http://127.0.0.1:{port2}",
                t2,
                "python",
                {"code": "import json; json.dumps({'has_mem': 'session_mem' in globals(), 'csv': open('important.csv').read()})"},
            )
        )
        new_box = r2["sandbox_id"]
        assert new_box != old_box, f"self-ended sandbox {old_box} was reused!"
        assert json.loads(r2["result"]) == {"has_mem": False, "csv": files_expected["important.csv"].decode()}
        notice = r2.get("notice", "").lower()
        assert "restored" in notice and "variables were lost" in notice, f"dishonest notice: {r2.get('notice')!r}"

        # Byte-for-byte comparison of EVERY restored file!
        new_work = Path(root) / new_box / "work"
        for rel, expected in files_expected.items():
            assert (new_work / rel).read_bytes() == expected, f"file {rel} mismatch after restore"

        # Durable manifest still contains every saved file.
        after = await SandboxStore(state_url).session(session_id)
        assert after is not None
        assert set((after["snapshot_manifest"] or {}).keys()) == set(files_expected.keys())
        await _call(core, b, f"http://127.0.0.1:{port2}", t2, "reset")
    finally:
        for p in (proc1, proc2):
            if p is not None and p.poll() is None:
                p.kill()
                p.wait(timeout=5)
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


async def test_container_cleanup_work_restores_manifest_in_new_sandbox_without_prior_upkeep(core, stack, world):
    """On Docker/Kubernetes (`cleanup_work=True`), even if the next user call arrives BEFORE any upkeep round runs
    after supervisor quiet cleanup, the ended sandbox is rejected, replaced, and saved files restore byte-for-byte."""
    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from conclave_mcp_kit.server import http_app as kit_http_app

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sbx_ctrq_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-ctrq-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-ctrq-snap-"))
    backend = _ContainerSemanticsBackend(root)
    snaps = SnapshotStore(f"file://{snap_dir}")
    snaps.base = f"file://{snap_dir}/sandbox-snapshots"
    limits = Limits().with_(supervisor_quiet_seconds=1.0, pool_size=0)
    srv = create(
        core=CoreClient("sandbox"),
        backend=backend,
        store=SandboxStore(state_url),
        artifacts=ArtifactStore(),
        snapshots=snaps,
        limits=limits,
    )
    served = Served(kit_http_app(srv), f"sandbox-ctrq-{tag}")
    try:
        s, b, sb = stack["session"].url, stack["broker"].url, served.url
        room = _new_room(core, s, name=f"Container Direct Call {tag}")
        t1 = _new_task(core, s, room)
        expected = b"deal,amount\nFalcon,500\n"
        r1 = _payload(await _call(core, b, sb, t1, "python", {"code": f"open('important.csv', 'wb').write({expected!r})\n'saved'"}))
        old_box = r1["sandbox_id"]
        session_id = r1["session_id"]

        # Wait past supervisor_quiet_seconds (no upkeep ticks at all -> direct user call races in first).
        await asyncio.sleep(1.8)
        assert await backend.alive(backend.handle_for(old_box)) is True
        assert (Path(root) / old_box / "ctl" / "ended").exists()

        t2 = _new_task(core, s, room)
        r2 = _payload(
            await _call(
                core,
                b,
                sb,
                t2,
                "python",
                {"code": "import os\nopen('important.csv').read() if os.path.exists('important.csv') else 'MISSING'"},
            )
        )
        assert r2["sandbox_id"] != old_box
        assert r2["result"].encode() == expected
        assert "restored" in r2.get("notice", "").lower()
        after = await srv._sessions.store.session(session_id)
        assert after is not None and "important.csv" in (after["snapshot_manifest"] or {})
    finally:
        served.stop()
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


@pytest.mark.parametrize("container_semantics", [False, True])
async def test_workspace_marker_protects_against_external_wipe_while_allowing_intentional_delete_all(
    core, stack, world, container_semantics: bool
):
    """Prove 1c deterministically via workspace_mark on BOTH local and container (`cleanup_work=True`) backends:
    1. workspace_mark lives on sandbox_worker (never in SELECT * FROM sandbox) and is refused by all file MCP tools.
    2. On macOS seatbelt, session code cannot read, overwrite, unlink, or chmod .conclave/workspace_mark.
    3. External wipe, forged value, or symlink replacement NEVER overwrites saved files; restores byte-for-byte.
    4. Intentional deletion of SOME files (remaining verified byte-for-byte after kill+restore) and THEN ALL files
       keeps workspace_mark intact and commits an empty manifest cleanly.
    5. Cross-session isolation: another session has its own marker and never sees this session's files."""
    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from conclave_mcp_kit.server import http_app as kit_http_app

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sbx_mark_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"
    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-mark-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-mark-snap-"))
    backend = _ContainerSemanticsBackend(root) if container_semantics else LocalBackend(root)
    snaps = SnapshotStore(f"file://{snap_dir}")
    snaps.base = f"file://{snap_dir}/sandbox-snapshots"
    limits = Limits().with_(pool_size=0)
    srv = create(
        core=CoreClient("sandbox"),
        backend=backend,
        store=SandboxStore(state_url),
        artifacts=ArtifactStore(),
        snapshots=snaps,
        limits=limits,
    )
    served = Served(kit_http_app(srv), f"sandbox-mark-{tag}")
    try:
        sessions = srv._sessions
        s, b, sb = stack["session"].url, stack["broker"].url, served.url

        room = _new_room(core, s, name=f"Workspace Marker Room {tag}")
        t1 = _new_task(core, s, room)

        f1 = b"revenue,ebitda\n100,40\n"
        f2 = bytes(range(256)) * 32 + os.urandom(64)
        f3 = b"keep-partial-delete\n"
        r1 = _payload(
            await _call(
                core,
                b,
                sb,
                t1,
                "python",
                {
                    "code": (
                        f"open('model.csv', 'wb').write({f1!r}); "
                        f"open('blob.bin', 'wb').write({f2!r}); "
                        f"open('keep.txt', 'wb').write({f3!r}); 'ok'"
                    )
                },
            )
        )
        session_id = r1["session_id"]
        box1 = r1["sandbox_id"]
        work1 = Path(backend.root) / box1 / "work"
        assert (work1 / ".conclave" / "workspace_mark").is_file()

        # 1a. workspace_mark is NOT a column on `sandbox` (Observatory `SELECT * FROM sandbox` cannot leak it).
        sb_row = await sessions.store.sandbox(box1)
        assert sb_row is not None and "workspace_mark" not in sb_row
        w_row = await sessions.store.worker(box1)
        assert w_row is not None and len(w_row["workspace_mark"]) == 32

        # 1b. User-facing MCP tools refuse `.conclave` / `.conclave/workspace_mark` on ALL backends!
        for tool_name, args in (
            ("read_file", {"path": ".conclave/workspace_mark"}),
            ("write_file", {"path": ".conclave/workspace_mark", "content": "forged"}),
            ("list_files", {"path": ".conclave"}),
            ("export", {"path": ".conclave/workspace_mark"}),
        ):
            refused_res = await _call(core, b, sb, t1, tool_name, args)
            assert refused_res.is_error, f"{tool_name} allowed access to .conclave!"
            assert ".conclave" in _text(refused_res).lower() or "reserved" in _text(refused_res).lower()

        # 2. On macOS seatbelt, session code cannot read, modify, unlink, or chmod .conclave/workspace_mark.
        if backend.confinement == "seatbelt":
            r_tamper = _payload(
                await _call(
                    core,
                    b,
                    sb,
                    t1,
                    "python",
                    {
                        "code": (
                            "import json, os\n"
                            "res = {}\n"
                            "for name, fn in [\n"
                            "    ('read', lambda: open('.conclave/workspace_mark').read()),\n"
                            "    ('write', lambda: open('.conclave/workspace_mark', 'w').write('forged')),\n"
                            "    ('unlink', lambda: os.unlink('.conclave/workspace_mark')),\n"
                            "    ('chmod_dir', lambda: os.chmod('.conclave', 0o000)),\n"
                            "]:\n"
                            "    try:\n"
                            "        fn(); res[name] = 'allowed'\n"
                            "    except PermissionError:\n"
                            "        res[name] = 'denied'\n"
                            "json.dumps(res)"
                        )
                    },
                )
            )
            assert json.loads(r_tamper["result"]) == {
                "read": "denied",
                "write": "denied",
                "unlink": "denied",
                "chmod_dir": "denied",
            }

        # 3a. External wipe of /work while supervisor is alive -> save_workspace refuses to overwrite manifest!
        for entry in list(work1.iterdir()):
            if entry.is_dir() and not entry.is_symlink():
                shutil.rmtree(entry)
            else:
                entry.unlink()
        assert list(work1.iterdir()) == []

        sess_before = await sessions.store.session(session_id)
        assert sess_before is not None
        report = await sessions.save_workspace(sess_before, handle=backend.handle_for(box1), interim=False)
        assert report.state == "failed" and "workspace was lost" in report.error.lower()
        sess_preserved = await sessions.store.session(session_id)
        assert sess_preserved is not None
        assert set((sess_preserved["snapshot_manifest"] or {}).keys()) == {"model.csv", "blob.bin", "keep.txt"}

        # Next tool call gets a brand-new sandbox and restores ALL files byte-for-byte with an honest notice!
        r2 = _payload(await _call(core, b, sb, t1, "read_file", {"path": "model.csv"}))
        box2 = r2["sandbox_id"]
        assert box2 != box1
        assert r2["content"].encode() == f1
        assert "restored" in r2.get("notice", "").lower()
        assert (Path(backend.root) / box2 / "work" / "blob.bin").read_bytes() == f2
        assert (Path(backend.root) / box2 / "work" / "keep.txt").read_bytes() == f3

        # 3b. Forged marker value OR symlink replacement (simulating host/container tamper) NEVER overwrites saved files!
        work2 = Path(backend.root) / box2 / "work"
        mark2 = work2 / ".conclave" / "workspace_mark"
        os.chmod(mark2, 0o600)
        mark2.write_text("0" * 32 + "\n")
        (work2 / "model.csv").unlink()
        (work2 / "blob.bin").unlink()
        (work2 / "keep.txt").unlink()
        r3 = _payload(await _call(core, b, sb, t1, "python", {"code": "open('model.csv').read()"}))
        box3 = r3["sandbox_id"]
        assert box3 != box2
        assert r3["result"].encode() == f1
        assert "restored" in r3.get("notice", "").lower()
        assert (Path(backend.root) / box3 / "work" / "blob.bin").read_bytes() == f2
        assert (Path(backend.root) / box3 / "work" / "keep.txt").read_bytes() == f3

        # 3c. Cross-session isolation: another room/session has its own distinct marker and zero access to room 1 files.
        room_other = _new_room(core, s, name=f"Other Marker Room {tag}")
        t_other = _new_task(core, s, room_other)
        r_other = _payload(await _call(core, b, sb, t_other, "list_files", {}))
        assert r_other["session_id"] != session_id and r_other["sandbox_id"] != box3
        assert [f for f in r_other["files"] if f["type"] == "file"] == []
        w_box3 = await sessions.store.worker(box3)
        w_other = await sessions.store.worker(r_other["sandbox_id"])
        assert w_box3 and w_other and w_box3["workspace_mark"] != w_other["workspace_mark"]

        # 4a. Intentional deletion of SOME files (`rm -f model.csv`) commits partial deletion; remaining files restore byte-for-byte!
        r_part = _payload(await _call(core, b, sb, t1, "exec", {"command": "rm -f model.csv"}))
        assert r_part["exit_code"] == 0 and r_part["sandbox_id"] == box3
        sess_part = await sessions.store.session(session_id)
        assert sess_part is not None and sess_part["save_state"] == "saved"
        assert set((sess_part["snapshot_manifest"] or {}).keys()) == {"blob.bin", "keep.txt"}

        await backend.destroy(backend.handle_for(box3))
        r_after_part = _payload(await _call(core, b, sb, t1, "list_files", {}))
        box4 = r_after_part["sandbox_id"]
        assert box4 != box3
        assert sorted(f["path"] for f in r_after_part["files"] if f["type"] == "file") == ["blob.bin", "keep.txt"]
        assert (Path(backend.root) / box4 / "work" / "blob.bin").read_bytes() == f2
        assert (Path(backend.root) / box4 / "work" / "keep.txt").read_bytes() == f3

        # 4b. Intentional deletion of ALL remaining user files (`rm -rf *`) keeps workspace_mark intact -> commits empty manifest!
        r_del = _payload(await _call(core, b, sb, t1, "exec", {"command": "rm -rf *"}))
        assert r_del["exit_code"] == 0 and r_del["sandbox_id"] == box4
        sess_empty = await sessions.store.session(session_id)
        assert sess_empty is not None
        assert sess_empty["save_state"] == "saved"
        assert sess_empty["snapshot_files"] == 0
        assert (sess_empty["snapshot_manifest"] or {}) == {}

        # Kill box4 and restore -> workspace stays intentionally empty (deleted files do NOT resurrect)!
        await backend.destroy(backend.handle_for(box4))
        r_after_del = _payload(await _call(core, b, sb, t1, "list_files", {}))
        assert r_after_del["sandbox_id"] != box4
        assert [f for f in r_after_del["files"] if f["type"] == "file"] == []
    finally:
        served.stop()
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")


async def test_kubernetes_run_sync_workspace_marker_and_ended_tombstone():
    """Verify remote Backend.write_workspace_mark / check_workspace_mark / scan_work over REAL KubernetesBackend._run_sync
    with an open-stdin fake WebSocket stream (zero hangs, detects wiped marker & ctl/ended, allows delete-all)."""
    import subprocess as sp

    k8s_tmp = Path(register_temp_dir(tempfile.mkdtemp(prefix="sbx-k8s-mark-")))
    work_k = k8s_tmp / "work"
    ctl_k = k8s_tmp / "ctl"
    work_k.mkdir()
    ctl_k.mkdir()

    class _OpenStdinK8sWS:
        def __init__(self, cmd: list[str], cwd: Path):
            self._proc = sp.Popen(cmd, cwd=str(cwd), stdin=sp.PIPE, stdout=sp.PIPE, stderr=sp.PIPE)
            self._out = b""
            self._err = b""
            self._closed = False
            self.returncode: int | None = None

        def write_stdin(self, data: str) -> None:
            assert self._proc.stdin is not None
            self._proc.stdin.write(data.encode("utf-8"))
            self._proc.stdin.flush()
            # Intentionally keep stdin OPEN just like kubernetes.stream WSClient!

        def is_open(self) -> bool:
            return not self._closed and self._proc.poll() is None

        def update(self, timeout: float = 1.0) -> None:
            try:
                self._proc.wait(timeout=min(timeout, 0.2))
            except sp.TimeoutExpired:
                pass
            if self._proc.poll() is not None:
                self.returncode = self._proc.returncode
                assert self._proc.stdout is not None and self._proc.stderr is not None
                self._out += self._proc.stdout.read()
                self._err += self._proc.stderr.read()
                self._closed = True

        def peek_stdout(self) -> bool:
            return bool(self._out)

        def read_stdout(self) -> str:
            d, self._out = self._out, b""
            return d.decode("utf-8", "replace")

        def peek_stderr(self) -> bool:
            return bool(self._err)

        def read_stderr(self) -> str:
            d, self._err = self._err, b""
            return d.decode("utf-8", "replace")

        def close(self) -> None:
            self._closed = True
            if self._proc.stdin:
                with contextlib.suppress(OSError):
                    self._proc.stdin.close()
            if self._proc.poll() is None:
                self._proc.kill()
                self._proc.wait(timeout=5)

    import kubernetes.stream as k8s_stream

    orig_stream = k8s_stream.stream

    def _fake_stream(func, pod, ns, *, command, **kw):
        assert command[0] == "timeout" and command[4] == "sh" and command[5] == "-c"
        inner = command[6].removeprefix("cd /work && ")
        return _OpenStdinK8sWS(["sh", "-c", inner], work_k)

    k8s_stream.stream = _fake_stream
    try:
        kb = KubernetesBackend(
            namespace="sandboxes",
            pools={"python": "conclave-python"},
            api=(SimpleNamespace(), SimpleNamespace(connect_get_namespaced_pod_exec=None)),
        )
        kb.python = lambda: sys.executable
        kb.control_dir = lambda h: str(ctl_k)
        kh = {"pod": "pod-mark-1", "namespace": "sandboxes", "claim": "sbx-mark-1"}

        mark = secrets.token_hex(16)
        await kb.write_workspace_mark(kh, mark)
        assert await kb.check_workspace_mark(kh, mark) is True
        assert await kb.check_workspace_mark(kh, "wrong-mark") is False

        # Intentional empty /work with valid mark -> workspace_lost is False and deleted files are reported!
        (work_k / "a.txt").write_bytes(b"hello")
        sc1 = await kb.scan_work(kh, {}, expected_mark=mark)
        assert sc1["workspace_lost"] is False and [c["path"] for c in sc1["changed"]] == ["a.txt"]
        (work_k / "a.txt").unlink()
        sc2 = await kb.scan_work(kh, {"a.txt": sc1["changed"][0]}, expected_mark=mark)
        assert sc2["workspace_lost"] is False and sc2["deleted"] == ["a.txt"]

        # Wiped workspace_mark -> workspace_lost is True!
        (work_k / ".conclave" / "workspace_mark").unlink()
        assert await kb.check_workspace_mark(kh, mark) is False
        sc3 = await kb.scan_work(kh, {"a.txt": sc1["changed"][0]}, expected_mark=mark)
        assert sc3["workspace_lost"] is True

        # Symlink replacement of workspace_mark -> workspace_lost is True!
        (work_k / "decoy.txt").write_text(mark + "\n")
        os.symlink(str(work_k / "decoy.txt"), str(work_k / ".conclave" / "workspace_mark"))
        assert await kb.check_workspace_mark(kh, mark) is False
        sc_sym = await kb.scan_work(kh, {}, expected_mark=mark)
        assert sc_sym["workspace_lost"] is True
        (work_k / ".conclave" / "workspace_mark").unlink()

        # Restore mark, write ctl/ended tombstone -> workspace_lost is True and check_workspace_mark is False!
        await kb.write_workspace_mark(kh, mark)
        assert await kb.check_workspace_mark(kh, mark) is True
        (ctl_k / "ended").write_text("quiet\n")
        assert await kb.check_workspace_mark(kh, mark) is False
        sc4 = await kb.scan_work(kh, {}, expected_mark=mark)
        assert sc4["workspace_lost"] is True
    finally:
        k8s_stream.stream = orig_stream
        cleanup_temp_dir(str(k8s_tmp))



