from __future__ import annotations

import asyncio
import contextlib
import json
import os
import secrets
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path
from types import SimpleNamespace

import psycopg
import pytest
from conclave_mcp_kit import ArtifactStore, CoreClient
from sandbox_mcp.backends.kubernetes import KubernetesBackend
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
async def test_server_stop_past_quiet_limit_never_reuses_ended_sandbox_and_restores_bytes(
    core, stack, world, container_semantics: bool
):
    """Hard-kill server #1, wait longer than supervisor_quiet_seconds so the supervisor self-terminates
    (deleting the folder locally, or writing ctl/ended + wiping /work with container semantics), then start
    real server #2: old sandbox is NEVER reused, all files restore byte-for-byte, and notice is honest."""
    import signal

    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from sandbox_mcp.py_worker.processes import _children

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

        for rel, expected in files_expected.items():
            assert (old_dir / "work" / rel).read_bytes() == expected

        os.kill(proc1.pid, signal.SIGKILL)
        proc1.wait(timeout=5)
        proc1 = None

        deadline = time.monotonic() + 6.0
        while time.monotonic() < deadline:
            if not _pid_alive(sup_pid) and not _pid_alive(runner_pid):
                if not container_semantics and not old_dir.exists():
                    break
                if (
                    container_semantics
                    and (old_dir / "ctl" / "ended").exists()
                    and not (old_dir / "work" / "important.csv").exists()
                ):
                    break
            await asyncio.sleep(0.15)
        assert not _pid_alive(sup_pid) and not _pid_alive(runner_pid)
        if container_semantics:
            assert (old_dir / "ctl" / "ended").exists(), "container self-end must write ctl/ended tombstone"
            assert list((old_dir / "work").iterdir()) == [], "container self-end must wipe /work"
        else:
            assert not old_dir.exists(), "local self-end must remove sandbox directory"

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
                {
                    "code": "import json; json.dumps({'has_mem': 'session_mem' in globals(), 'csv': open('important.csv').read()})"
                },
            )
        )
        new_box = r2["sandbox_id"]
        assert new_box != old_box, f"self-ended sandbox {old_box} was reused!"
        assert json.loads(r2["result"]) == {"has_mem": False, "csv": files_expected["important.csv"].decode()}
        notice = r2.get("notice", "").lower()
        assert "restored" in notice and "variables were lost" in notice, (
            f"dishonest notice: {r2.get('notice')!r}"
        )

        new_work = Path(root) / new_box / "work"
        for rel, expected in files_expected.items():
            assert (new_work / rel).read_bytes() == expected, f"file {rel} mismatch after restore"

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


async def test_container_cleanup_work_restores_manifest_in_new_sandbox_without_prior_upkeep(
    core, stack, world
):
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
        r1 = _payload(
            await _call(
                core,
                b,
                sb,
                t1,
                "python",
                {"code": f"open('important.csv', 'wb').write({expected!r})\n'saved'"},
            )
        )
        old_box = r1["sandbox_id"]
        session_id = r1["session_id"]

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
                {
                    "code": "import os\nopen('important.csv').read() if os.path.exists('important.csv') else 'MISSING'"
                },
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

        sb_row = await sessions.store.sandbox(box1)
        assert sb_row is not None and "workspace_mark" not in sb_row
        w_row = await sessions.store.worker(box1)
        assert w_row is not None and len(w_row["workspace_mark"]) == 32

        for tool_name, args in (
            ("read_file", {"path": ".conclave/workspace_mark"}),
            ("write_file", {"path": ".conclave/workspace_mark", "content": "forged"}),
            ("list_files", {"path": ".conclave"}),
            ("export", {"path": ".conclave/workspace_mark"}),
        ):
            refused_res = await _call(core, b, sb, t1, tool_name, args)
            assert refused_res.is_error, f"{tool_name} allowed access to .conclave!"
            assert ".conclave" in _text(refused_res).lower() or "reserved" in _text(refused_res).lower()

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
        assert set((sess_preserved["snapshot_manifest"] or {}).keys()) == {
            "model.csv",
            "blob.bin",
            "keep.txt",
        }

        r2 = _payload(await _call(core, b, sb, t1, "read_file", {"path": "model.csv"}))
        box2 = r2["sandbox_id"]
        assert box2 != box1
        assert r2["content"].encode() == f1
        assert "restored" in r2.get("notice", "").lower()
        assert (Path(backend.root) / box2 / "work" / "blob.bin").read_bytes() == f2
        assert (Path(backend.root) / box2 / "work" / "keep.txt").read_bytes() == f3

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

        room_other = _new_room(core, s, name=f"Other Marker Room {tag}")
        t_other = _new_task(core, s, room_other)
        r_other = _payload(await _call(core, b, sb, t_other, "list_files", {}))
        assert r_other["session_id"] != session_id and r_other["sandbox_id"] != box3
        assert [f for f in r_other["files"] if f["type"] == "file"] == []
        w_box3 = await sessions.store.worker(box3)
        w_other = await sessions.store.worker(r_other["sandbox_id"])
        assert w_box3 and w_other and w_box3["workspace_mark"] != w_other["workspace_mark"]

        r_part = _payload(await _call(core, b, sb, t1, "exec", {"command": "rm -f model.csv"}))
        assert r_part["exit_code"] == 0 and r_part["sandbox_id"] == box3
        sess_part = await sessions.store.session(session_id)
        assert sess_part is not None and sess_part["save_state"] == "saved"
        assert set((sess_part["snapshot_manifest"] or {}).keys()) == {"blob.bin", "keep.txt"}

        await backend.destroy(backend.handle_for(box3))
        r_after_part = _payload(await _call(core, b, sb, t1, "list_files", {}))
        box4 = r_after_part["sandbox_id"]
        assert box4 != box3
        assert sorted(f["path"] for f in r_after_part["files"] if f["type"] == "file") == [
            "blob.bin",
            "keep.txt",
        ]
        assert (Path(backend.root) / box4 / "work" / "blob.bin").read_bytes() == f2
        assert (Path(backend.root) / box4 / "work" / "keep.txt").read_bytes() == f3

        r_del = _payload(await _call(core, b, sb, t1, "exec", {"command": "rm -rf *"}))
        assert r_del["exit_code"] == 0 and r_del["sandbox_id"] == box4
        sess_empty = await sessions.store.session(session_id)
        assert sess_empty is not None
        assert sess_empty["save_state"] == "saved"
        assert sess_empty["snapshot_files"] == 0
        assert (sess_empty["snapshot_manifest"] or {}) == {}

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

        (work_k / "a.txt").write_bytes(b"hello")
        sc1 = await kb.scan_work(kh, {}, expected_mark=mark)
        assert sc1["workspace_lost"] is False and [c["path"] for c in sc1["changed"]] == ["a.txt"]
        (work_k / "a.txt").unlink()
        sc2 = await kb.scan_work(kh, {"a.txt": sc1["changed"][0]}, expected_mark=mark)
        assert sc2["workspace_lost"] is False and sc2["deleted"] == ["a.txt"]

        (work_k / ".conclave" / "workspace_mark").unlink()
        assert await kb.check_workspace_mark(kh, mark) is False
        sc3 = await kb.scan_work(kh, {"a.txt": sc1["changed"][0]}, expected_mark=mark)
        assert sc3["workspace_lost"] is True

        (work_k / "decoy.txt").write_text(mark + "\n")
        os.symlink(str(work_k / "decoy.txt"), str(work_k / ".conclave" / "workspace_mark"))
        assert await kb.check_workspace_mark(kh, mark) is False
        sc_sym = await kb.scan_work(kh, {}, expected_mark=mark)
        assert sc_sym["workspace_lost"] is True
        (work_k / ".conclave" / "workspace_mark").unlink()

        await kb.write_workspace_mark(kh, mark)
        assert await kb.check_workspace_mark(kh, mark) is True
        (ctl_k / "ended").write_text("quiet\n")
        assert await kb.check_workspace_mark(kh, mark) is False
        sc4 = await kb.scan_work(kh, {}, expected_mark=mark)
        assert sc4["workspace_lost"] is True
    finally:
        k8s_stream.stream = orig_stream
        cleanup_temp_dir(str(k8s_tmp))
