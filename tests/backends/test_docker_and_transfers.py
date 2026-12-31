from types import SimpleNamespace

import pytest
from sandbox_mcp.backends import SandboxPathError
from sandbox_mcp.backends.kubernetes import KubernetesBackend
from sandbox_mcp.backends.local.backend import LocalBackend

from tests.backends.helpers import FakeCore, FakeCustom


async def test_docker_alive_and_check_mark_distinguish_definite_from_unknown():
    """A26: only definite answers (not found, exited, wrong marker) return False; timeouts and API errors must raise."""
    from sandbox_mcp.backends.base.results import ExecResult
    from sandbox_mcp.backends.docker import DockerBackend

    db = DockerBackend()
    h = {"container": "conclave-sbx-sbx_1"}

    async def ret(res: ExecResult):
        async def _fake(*args, **kw):
            return res

        return _fake

    db._docker = await ret(ExecResult(0, "true\n", ""))
    assert await db.alive(h) is True

    db._docker = await ret(ExecResult(0, "false\n", ""))
    assert await db.alive(h) is False

    db._docker = await ret(ExecResult(1, "", "Error: No such object: conclave-sbx-sbx_1\n"))
    assert await db.alive(h) is False

    db._docker = await ret(ExecResult(-9, "", "", timed_out=True))
    with pytest.raises((TimeoutError, RuntimeError)):
        await db.alive(h)

    db._docker = await ret(ExecResult(1, "", "Cannot connect to the Docker daemon\n"))
    with pytest.raises(RuntimeError):
        await db.alive(h)

    kb = KubernetesBackend(
        namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeCustom(), FakeCore())
    )
    kh = {"claim": "sbx-1", "sandbox": "pool-abc", "pod": "pool-abc", "namespace": "sandboxes"}

    async def run_returning(res: ExecResult):
        async def _fake(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
            return res

        return _fake

    kb.run = await run_returning(ExecResult(0, "ok\n", ""))
    assert await kb.check_workspace_mark(kh, "abc") is True

    kb.run = await run_returning(ExecResult(0, "bad\n", ""))
    assert await kb.check_workspace_mark(kh, "abc") is False

    kb.run = await run_returning(ExecResult(0, "ended\n", ""))
    assert await kb.check_workspace_mark(kh, "abc") is False

    kb.run = await run_returning(ExecResult(-9, "", "", timed_out=True))
    with pytest.raises((TimeoutError, RuntimeError)):
        await kb.check_workspace_mark(kh, "abc")

    kb.run = await run_returning(ExecResult(1, "", "apiserver unavailable"))
    with pytest.raises(RuntimeError):
        await kb.check_workspace_mark(kh, "abc")


async def test_batched_transfer_chunked_k8s_put_and_security(tmp_path, monkeypatch):
    """A29: small files transfer in batched tar execs both ways with SHA-256 and path/link checks;
    large files keep streaming; Kubernetes write_stdin and put_file chunk large transfers."""
    import base64
    import hashlib
    import io
    import os
    import tarfile

    from kubernetes import client
    from kubernetes.stream import ws_client
    from sandbox_mcp.backends.base import file_transfers, snapshot_restores, snapshot_uploads
    from sandbox_mcp.backends.base.results import ExecResult
    from sandbox_mcp.snapshots.store import SnapshotStore

    ws_writes: list[str] = []

    class RecordingWS:
        def __init__(self):
            self._open = True

        def write_stdin(self, data):
            ws_writes.append(data)

        def is_open(self):
            return self._open

        def update(self, timeout=0):
            if timeout > 0 and ws_writes:
                self._open = False

        def peek_stdout(self):
            return ""

        def read_stdout(self):
            return ""

        def peek_stderr(self):
            return ""

        def read_stderr(self):
            return ""

        @property
        def returncode(self):
            return 0

        def close(self):
            self._open = False

    cfg = client.Configuration()
    cfg.host = "https://k8s.test"
    core = client.CoreV1Api(api_client=client.ApiClient(configuration=cfg))
    monkeypatch.setattr(ws_client, "WSClient", lambda *a, **kw: RecordingWS())
    kb_ws = KubernetesBackend(
        namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeCustom(), core)
    )
    big_stdin = "A" * 200_000
    res = kb_ws._run_sync({"pod": "p1", "namespace": "sandboxes"}, "cat >/dev/null", 10, big_stdin)
    assert res.exit_code == 0
    assert len(ws_writes) >= 4, f"expected chunked write_stdin, got {len(ws_writes)} write(s)"
    assert all(len(w) <= 65_536 for w in ws_writes)
    assert "".join(ws_writes) == big_stdin

    local = LocalBackend(str(tmp_path / "boxes"))
    h1 = await local.create("a29-src", "python")
    h2 = await local.create("a29-dst", "python")
    snaps = SnapshotStore(f"file://{tmp_path / 'snaps'}")
    snaps.base = f"file://{tmp_path / 'snaps'}/sandbox-snapshots"

    kb = KubernetesBackend(
        namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeCustom(), FakeCore())
    )
    kb.python = local.python
    kh = {"claim": "sbx-a29", "sandbox": "pool-a29", "pod": "pool-a29", "namespace": "sandboxes"}
    exec_count = 0

    def bind_target(target_h):
        async def _run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
            nonlocal exec_count
            exec_count += 1
            return await local.run(
                target_h, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds
            )

        kb.run = _run

    try:
        monkeypatch.setattr(file_transfers, "PART_BYTES", 32_000)
        monkeypatch.setattr(snapshot_restores, "PART_BYTES", 32_000)
        monkeypatch.setattr(snapshot_uploads, "PART_BYTES", 32_000)
        bind_target(h1)
        exec_count = 0
        big_data = os.urandom(90_000)
        await kb.put_file(kh, "sub/big.bin", big_data)
        assert exec_count >= 3, f"expected chunked put_file execs, got {exec_count}"
        assert (tmp_path / "boxes" / "a29-src" / "work" / "sub" / "big.bin").read_bytes() == big_data
        conclave_entries = list((tmp_path / "boxes" / "a29-src" / "work" / ".conclave").iterdir())
        assert not any(p.name.startswith(".put-") for p in conclave_entries)

        monkeypatch.setattr(file_transfers, "PART_BYTES", 4_000_000)
        monkeypatch.setattr(snapshot_restores, "PART_BYTES", 4_000_000)
        monkeypatch.setattr(snapshot_uploads, "PART_BYTES", 4_000_000)
        src_work = tmp_path / "boxes" / "a29-src" / "work"
        expected_small: dict[str, bytes] = {}
        for i in range(350):
            rel = f"batch/{i // 50}/f_{i:03d}.txt"
            p = src_work / rel
            p.parent.mkdir(parents=True, exist_ok=True)
            body = f"payload-{i}-" + ("x" * (i % 97))
            raw = body.encode()
            p.write_bytes(raw)
            expected_small[rel] = raw

        scan = await kb.scan_work(kh, {}, interim=False)
        small_entries = [c for c in scan["changed"] if c["path"] in expected_small]
        assert len(small_entries) == 350

        batch_specs = [
            {
                **c,
                "uri": snaps.blob_place("spc_1", 1, "ses_a29", c["sha256"]),
            }
            for c in small_entries
        ]
        progress_save = 0

        async def bump_save():
            nonlocal progress_save
            progress_save += 1

        exec_count = 0
        save_res = await kb.upload_work_files_batch(
            kh,
            batch_specs,
            max_bytes=10_000_000,
            snapshots=snaps,
            space="spc_1",
            on_progress=bump_save,
        )
        assert exec_count <= 3, f"saving 350 small files took {exec_count} execs (expected batched <= 3)"
        assert progress_save >= 1
        assert len(save_res) == 350 and all(status == "ok" for status, _ in save_res.values())

        bind_target(h2)
        restore_specs = [
            {
                "path": c["path"],
                "uri": snaps.blob_place("spc_1", 1, "ses_a29", c["sha256"]),
                "sha256": c["sha256"],
                "bytes": c["bytes"],
                "mtime_ns": c["mtime_ns"],
                "mode": c["mode"],
            }
            for c in small_entries
        ]
        progress_restore = 0

        async def bump_restore():
            nonlocal progress_restore
            progress_restore += 1

        exec_count = 0
        restored, missing = await kb.restore_work_files_batch(
            kh, restore_specs, snapshots=snaps, on_progress=bump_restore
        )
        assert exec_count <= 3, f"restoring 350 small files took {exec_count} execs (expected batched <= 3)"
        assert progress_restore >= 1
        assert len(restored) == 350 and missing == []

        dst_work = tmp_path / "boxes" / "a29-dst" / "work"
        for rel, raw in expected_small.items():
            assert (dst_work / rel).read_bytes() == raw

        known = {c["path"]: c for c in small_entries}
        rescan = await kb.scan_work(kh, known, interim=False)
        assert rescan["changed"] == [] and rescan["deleted"] == []

        def _tar_b64(members: list[tuple[tarfile.TarInfo, bytes | None]]) -> str:
            buf = io.BytesIO()
            with tarfile.open(fileobj=buf, mode="w:gz") as tf:
                for info, content in members:
                    tf.addfile(info, io.BytesIO(content) if content is not None else None)
            return base64.b64encode(buf.getvalue()).decode()

        good_bytes = b"good-content"
        good_sha = hashlib.sha256(good_bytes).hexdigest()
        bad_info = tarfile.TarInfo("a.txt")
        bad_info.size = len(b"tampered-txt")
        link_info = tarfile.TarInfo("link.txt")
        link_info.type = tarfile.SYMTYPE
        link_info.linkname = "/etc/passwd"
        esc_info = tarfile.TarInfo("../escape.txt")
        esc_info.size = 4
        fake_tar = _tar_b64([(bad_info, b"tampered-txt"), (link_info, None), (esc_info, b"evil")])

        async def malicious_run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
            return ExecResult(0, fake_tar, "")

        kb.run = malicious_run
        sec_uri = snaps.blob_place("spc_1", 1, "ses_a29", good_sha)
        sec_res = await kb.upload_work_files_batch(
            kh,
            [
                {
                    "path": "a.txt",
                    "sha256": good_sha,
                    "bytes": len(good_bytes),
                    "mtime_ns": 1,
                    "mode": 0o644,
                    "uri": sec_uri,
                }
            ],
            max_bytes=10_000_000,
            snapshots=snaps,
            space="spc_1",
        )
        assert sec_res[good_sha][0] != "ok"

        bind_target(h2)
        with pytest.raises(SandboxPathError):
            await kb.restore_work_files_batch(
                kh,
                [
                    {
                        "path": "../escape.txt",
                        "uri": sec_uri,
                        "sha256": good_sha,
                        "bytes": 12,
                        "mtime_ns": 1,
                        "mode": 0o644,
                    }
                ],
                snapshots=snaps,
            )
        os.symlink("/etc/hosts", dst_work / "sym_target.txt")
        valid_uri = snaps.blob_place("spc_1", 1, "ses_a29", small_entries[0]["sha256"])
        with pytest.raises(SandboxPathError):
            await kb.restore_work_files_batch(
                kh,
                [
                    {
                        "path": "sym_target.txt",
                        "uri": valid_uri,
                        "sha256": small_entries[0]["sha256"],
                        "bytes": small_entries[0]["bytes"],
                        "mtime_ns": small_entries[0]["mtime_ns"],
                        "mode": 0o644,
                    }
                ],
                snapshots=snaps,
            )
    finally:
        await local.destroy(h1)
        await local.destroy(h2)


def test_snapshot_store_s3_default_avoids_artifacts_prefix(monkeypatch):
    """A80: default S3 SnapshotStore base sits under top-level sandbox-snapshots/, never nested under artifacts/."""
    from sandbox_mcp.snapshots.store import SnapshotStore

    monkeypatch.delenv("CONCLAVE_SNAPSHOT_BASE", raising=False)
    s = SnapshotStore("s3://my-bucket/artifacts")
    assert s.base == "s3://my-bucket/sandbox-snapshots"
    s_trailing = SnapshotStore("s3://my-bucket/artifacts/")
    assert s_trailing.base == "s3://my-bucket/sandbox-snapshots"
    s_local = SnapshotStore("file:///tmp/art")
    assert s_local.base == "file:///tmp/art/sandbox-snapshots"
    monkeypatch.setenv("CONCLAVE_SNAPSHOT_BASE", "s3://custom-bucket/custom-snaps/")
    s_env = SnapshotStore("s3://my-bucket/artifacts")
    assert s_env.base == "s3://custom-bucket/custom-snaps"


async def test_a_command_that_prints_a_lot_sends_only_its_start_and_end(tmp_path):
    from sandbox_mcp.backends.base.limits import KEEP_BYTES, MAX_OUTPUT

    b = LocalBackend(str(tmp_path))
    h = await b.create("loud", "python")
    try:
        loud = "echo first; head -c 30000000 /dev/zero | tr '\\0' x; echo; echo last; echo oops >&2; exit 7"
        r = await b.run_command(h, loud, 60)
        assert (r.exit_code, r.stderr, r.timed_out) == (7, "oops\n", False)
        assert len(r.stdout) < 2 * KEEP_BYTES + 100
        assert (
            r.stdout.startswith("first\nxxx") and r.stdout.endswith("xxx\nlast\n") and "[clipped]" in r.stdout
        )
        shown = r.clipped()["stdout"]
        assert MAX_OUTPUT <= len(shown) < MAX_OUTPUT + 100 and shown.endswith("last\n")

        r = await b.run_command(h, "printf '%s\\n' \"it's\" 'é'\npwd > where\ncat; test -s where", 30)
        assert (r.exit_code, r.stdout, r.stderr) == (0, "it's\né\n", "")
        exact = await b.run_command(h, f"head -c {2 * KEEP_BYTES} /dev/zero | tr '\\0' y", 30)
        assert exact.stdout == "y" * (2 * KEEP_BYTES)

        slow = await b.run_command(h, "echo begun; yes", 1)
        assert slow.timed_out and slow.exit_code != 0
        assert slow.stdout.startswith("begun\ny\n") and len(slow.stdout) < 2 * KEEP_BYTES + 100
        quiet = await b.run_command(h, "echo begun; sleep 30", 1)
        assert quiet.timed_out and quiet.stdout == "begun\n"
    finally:
        await b.destroy(h)


async def test_a_flooded_channel_is_cut_off_instead_of_filling_the_server(tmp_path, monkeypatch):
    """Session code can write past the wrapper, so each transport also stops at a limit of its own."""
    import asyncio
    import time

    from kubernetes import stream as kubernetes_stream
    from sandbox_mcp.backends import kubernetes
    from sandbox_mcp.backends.base import limits as base_limits
    from sandbox_mcp.backends.base import results as base_results
    from sandbox_mcp.backends.docker import DockerBackend

    assert base_limits.MAX_STREAM_BYTES > base_limits.MAX_EXPORT_BYTES * 4 / 3
    monkeypatch.setattr(base_limits, "MAX_STREAM_BYTES", 1_000_000)
    monkeypatch.setattr(base_results, "MAX_STREAM_BYTES", 1_000_000)
    monkeypatch.setattr(kubernetes, "MAX_STREAM_BYTES", 1_000_000)
    local = LocalBackend(str(tmp_path))
    h = await local.create("flood", "python")
    t0 = time.monotonic()
    try:
        r = await local.run(h, "yes", 60)
        assert (r.exit_code, r.stdout, r.stderr, r.timed_out) == (1, "", base_limits.TOO_MUCH, False)
        r = await local.run(h, "yes >&2", 60)
        assert (r.exit_code, r.stderr) == (1, base_limits.TOO_MUCH)
        fine = await local.run(h, "head -c 900000 /dev/zero | tr '\\0' z", 60)
        assert fine.exit_code == 0 and len(fine.stdout) == 900_000
    finally:
        await local.destroy(h)

    docker = tmp_path / "docker"
    docker.write_text("#!/bin/sh\nexec yes\n")
    docker.chmod(0o755)
    r = await DockerBackend("image", str(docker)).run({"container": "c"}, "yes", 60)
    assert (r.exit_code, r.stderr) == (1, base_limits.TOO_MUCH)

    class Flood:
        sock = SimpleNamespace(ping=lambda: None)
        returncode = None
        frames = 0
        closed = False

        def is_open(self):
            return not self.closed

        def update(self, timeout=0):
            self.frames += 1

        def peek_stdout(self):
            return "x"

        def read_stdout(self):
            return "x" * 100_000

        def peek_stderr(self):
            return ""

        def close(self):
            self.closed = True

    flood = Flood()
    monkeypatch.setattr(kubernetes_stream, "stream", lambda *a, **k: flood)
    kb = KubernetesBackend(namespace="sandboxes", pools={}, api=(None, None))
    monkeypatch.setattr(
        kb, "_exec_core", lambda: (SimpleNamespace(connect_get_namespaced_pod_exec=None), lambda: None)
    )
    r = await asyncio.wait_for(kb.run({"pod": "p", "namespace": "n"}, "yes", 60), 30)
    assert (r.exit_code, r.stderr, flood.frames, flood.closed) == (1, base_limits.TOO_MUCH, 11, True)
    assert time.monotonic() - t0 < 30


async def test_fs_ops_error_messages_non_symlink_enotdir_and_non_ascii_mark(tmp_path):
    """L1/L2/L3: remote errors stay concise, file-in-the-way raises RuntimeError (not path escape), non-ASCII mark -> False."""
    import os
    from pathlib import Path

    from sandbox_mcp.backends.base import file_transfers, snapshot_restores, snapshot_uploads
    from sandbox_mcp.backends.base import limits as base_limits
    from sandbox_mcp.backends.base.backend import Backend

    local = LocalBackend(str(tmp_path))
    h = await local.create("errcheck", "python")
    try:
        work = Path(h["work"])
        await local.put_file(h, "blocker", b"plain")
        with pytest.raises(RuntimeError, match="FileExistsError|NotADirectoryError"):
            await local.put_file(h, "blocker/child.txt", b"small")

        orig_part = base_limits.PART_BYTES
        file_transfers.PART_BYTES = 16
        snapshot_restores.PART_BYTES = 16
        snapshot_uploads.PART_BYTES = 16
        try:
            with pytest.raises(RuntimeError, match="NotADirectoryError|FileExistsError"):
                await local.put_file(h, "blocker/big.txt", b"x" * 64)
            os.symlink("/tmp", work / "symdir")
            with pytest.raises(SandboxPathError):
                await local.put_file(h, "symdir/big.txt", b"x" * 64)
        finally:
            file_transfers.PART_BYTES = orig_part
            snapshot_restores.PART_BYTES = orig_part
            snapshot_uploads.PART_BYTES = orig_part

        mark_file = work / ".conclave" / "workspace_mark"
        mark_file.parent.mkdir(parents=True, exist_ok=True)
        mark_file.write_bytes("café\n".encode())
        assert await local.check_workspace_mark(h, "expected") is False
        assert await Backend.check_workspace_mark(local, h, "expected") is False
    finally:
        await local.destroy(h)
