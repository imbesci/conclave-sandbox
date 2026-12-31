from __future__ import annotations

import asyncio
import contextlib
import hashlib
import io
import secrets
import subprocess
import sys
import tarfile
import time
from pathlib import Path
from types import SimpleNamespace

import openpyxl
from sandbox_mcp.backends.kubernetes import KubernetesBackend
from sandbox_mcp.office_worker.in_sandbox import run_office_in_executor
from sandbox_mcp.snapshots.store import SnapshotStore
from sandbox_mcp.worker import Worker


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

    await kb.put_file(handle, "control.txt", b"exact-bytes")
    assert await kb.get_file(handle, "control.txt") == b"exact-bytes"
    listed = await kb.list_files(handle, ".")
    assert any(f["path"] == "control.txt" for f in listed)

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
    assert (
        hashed is not None
        and hashed["sha256"] == hashlib.sha256(b"saved").hexdigest()
        and hashed["bytes"] == 5
    )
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
    await kb.restore_work_file(
        handle, "restored.txt", uri=blob_uri, sha256=sha, mtime_ns=0, mode=0o644, snapshots=snaps
    )
    assert (work / "restored.txt").read_bytes() == b"saved"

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

    await kb.start_job(handle, "job_aabbccdde0", "echo k8s_bg_ok")
    for _ in range(30):
        st = await kb.job_status(handle, "job_aabbccdde0")
        if st["state"] == "done":
            break
        await asyncio.sleep(0.05)
    assert st["state"] == "done" and st["exit_code"] == 0 and "k8s_bg_ok" in st["log_tail"]
    assert not await kb.jobs_running(handle)

    wb = openpyxl.Workbook()
    wb.active["A1"] = "K8sCell"
    xl_buf = io.BytesIO()
    wb.save(xl_buf)
    inspected = await run_office_in_executor(
        kb, handle, "inspect", data=xl_buf.getvalue(), params={"filename": "k8s.xlsx"}
    )
    assert inspected["ok"] is True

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
