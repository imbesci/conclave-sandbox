from datetime import timedelta
from types import SimpleNamespace

import pytest
from sandbox_mcp.backends import SandboxPathError, safe_path
from sandbox_mcp.backends.kubernetes import KubernetesBackend, claim_manifest, parse_pools
from sandbox_mcp.backends.local import LocalBackend


@pytest.mark.parametrize("bad", ["/etc/passwd", "..", "../x", "a/../../b", "", "a\x00b"])
def test_safe_path_refuses_escapes(bad):
    with pytest.raises(SandboxPathError):
        safe_path(bad)


def test_safe_path_normalizes():
    assert safe_path("a/./b/../c.txt") == "a/c.txt"


async def test_local_files_round_trip_binary(tmp_path):
    b = LocalBackend(str(tmp_path))
    h = await b.create("s1", "python")
    try:
        blob = bytes(range(256)) * 50
        await b.put_file(h, "x/y.bin", blob)
        assert await b.get_file(h, "x/y.bin") == blob
        assert {"path": "x/y.bin", "type": "file", "bytes": len(blob)} in await b.list_files(h)
    finally:
        await b.destroy(h)
    assert not (tmp_path / "s1").exists()


def test_claim_manifest_binds_a_warm_pool_and_a_hard_shutdown():
    m = claim_manifest("sandboxes", "sbx_1", "conclave-python", timedelta(hours=8))
    assert m["apiVersion"] == "extensions.agents.x-k8s.io/v1beta1" and m["kind"] == "SandboxClaim"
    assert m["spec"]["warmPoolRef"] == {"name": "conclave-python"}
    assert m["spec"]["lifecycle"]["shutdownPolicy"] == "Delete" and m["spec"]["lifecycle"]["shutdownTime"].endswith("Z")
    assert m["metadata"]["labels"]["conclave/sandbox"] == "sbx_1"


def test_parse_pools():
    assert parse_pools("python=conclave-python, analytics=conclave-analytics") == {"python": "conclave-python", "analytics": "conclave-analytics"}


class FakeCustom:
    def __init__(self):
        self.created, self.deleted, self.polls = [], [], 0

    def create_namespaced_custom_object(self, group, version, ns, plural, body):
        self.created.append((group, plural, body))

    def get_namespaced_custom_object(self, group, version, ns, plural, name):
        if plural == "sandboxclaims":
            self.polls += 1
            return {"status": {"sandbox": {"name": "pool-abc"}}} if self.polls > 1 else {"status": {}}
        return {"status": {"selector": "agents.x-k8s.io/sandbox-name-hash=abc"}}

    def delete_namespaced_custom_object(self, group, version, ns, plural, name):
        self.deleted.append(name)


class FakeCore:
    def list_namespaced_pod(self, ns, label_selector):
        assert label_selector == "agents.x-k8s.io/sandbox-name-hash=abc"
        pod = SimpleNamespace(metadata=SimpleNamespace(name="pool-abc"),
                              status=SimpleNamespace(phase="Running", container_statuses=[SimpleNamespace(ready=True)]))
        return SimpleNamespace(items=[pod])


async def test_kubernetes_create_waits_for_the_claim_and_finds_the_pod():
    custom = FakeCustom()
    b = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(custom, FakeCore()))
    handle = await b.create("sbx_1", "python")
    assert handle == {"claim": "sbx-sbx_1", "sandbox": "pool-abc", "pod": "pool-abc", "namespace": "sandboxes"}
    assert custom.created[0][1] == "sandboxclaims"
    await b.destroy(handle)
    assert custom.deleted == ["sbx-sbx_1"]


async def test_kubernetes_backend_runs_worker_pack_unpack_and_jobs(tmp_path):
    """Run the exact same Worker, pack/unpack, and job recipes through KubernetesBackend by bridging _run_sync to a local dir."""
    import asyncio
    import secrets

    from sandbox_mcp.worker import Worker

    local = LocalBackend(str(tmp_path))
    local_h = await local.create("k8s-sim", "python")
    local_h2: dict | None = None
    h: dict | None = None
    # Run KubernetesBackend with its _run_sync bridged to LocalBackend so every shared Backend/Worker recipe runs identically.
    custom = FakeCustom()
    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(custom, FakeCore()))
    kb.work_dir = lambda h: local.work_dir(local_h)
    kb.control_dir = lambda h: local.control_dir(local_h)
    kb.python = local.python
    kb.runner_config = lambda h: local.runner_config(local_h)

    async def bridged_run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
        return await local.run(local_h, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds)

    kb.run = bridged_run
    try:
        h = await kb.create("sbx_k1", "python")
        assert kb.handle_for("sbx_k1") == {"claim": "sbx-sbx_k1", "namespace": "sandboxes"}

        # Persistent Python worker works through KubernetesBackend.
        w = Worker(kb)
        key = secrets.token_hex(32)
        await w.start(h, key, 1)
        r1 = await w.run(h, key, 1, ".conclave/cells/c1.py", "a = 21\na * 2", 30)
        assert r1["exit_code"] == 0 and r1["result"] == "42"
        r2 = await w.run(h, key, 1, ".conclave/cells/c2.py", "open('k8s.txt', 'w').write(str(a))\na + 1", 30)
        assert r2["exit_code"] == 0 and r2["result"] == "22"

        # Pack and restore into a second clean sandbox.
        archive, skipped, kept = await kb.pack(h, max_bytes=1_000_000)
        assert kept == 1 and skipped == []
        local_h2 = await local.create("k8s-sim-2", "python")
        await local.unpack(local_h2, archive)
        assert await local.get_file(local_h2, "k8s.txt") == b"21"

        # Background jobs via file locks work identically.
        await kb.start_job(h, "job_0123456789", "echo hello-k8s")
        for _ in range(30):
            st = await kb.job_status(h, "job_0123456789")
            if st["state"] == "done":
                break
            await asyncio.sleep(0.1)
        assert st["state"] == "done" and st["exit_code"] == 0 and "hello-k8s" in st["log_tail"]
    finally:
        await local.destroy(local_h)
        if local_h2:
            await local.destroy(local_h2)
        if h:
            await kb.destroy(h)
    assert custom.deleted == ["sbx-sbx_k1"]


async def test_kubernetes_eviction_detection_and_incremental_save_restore(tmp_path):
    """Prove KubernetesBackend detects evicted/terminating/404 pods and runs incremental scan/upload/restore."""
    import os

    from kubernetes.client.exceptions import ApiException
    from sandbox_mcp.snapshots import SnapshotStore

    class StatefulCore:
        def __init__(self):
            self.phase = "Running"
            self.reason = None
            self.ready = True
            self.deletion_timestamp = None
            self.missing = False

        def list_namespaced_pod(self, ns, label_selector):
            pod = SimpleNamespace(
                metadata=SimpleNamespace(name="pool-abc", deletion_timestamp=self.deletion_timestamp),
                status=SimpleNamespace(
                    phase=self.phase,
                    reason=self.reason,
                    container_statuses=[SimpleNamespace(ready=self.ready)],
                ),
            )
            return SimpleNamespace(items=[pod])

        def read_namespaced_pod(self, name, ns):
            if self.missing:
                raise ApiException(status=404, reason="Not Found")
            return SimpleNamespace(
                metadata=SimpleNamespace(name=name, deletion_timestamp=self.deletion_timestamp),
                status=SimpleNamespace(
                    phase=self.phase,
                    reason=self.reason,
                    container_statuses=[SimpleNamespace(ready=self.ready)],
                ),
            )

    core = StatefulCore()
    custom = FakeCustom()
    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(custom, core))
    h = await kb.create("sbx_ev1", "python")

    # Running & ready -> alive.
    assert await kb.alive(h) is True

    # Evicted pod -> NOT alive!
    core.phase = "Failed"
    core.reason = "Evicted"
    assert await kb.alive(h) is False

    # Terminating pod -> NOT alive!
    core.phase = "Running"
    core.reason = None
    core.deletion_timestamp = "2026-12-24T00:00:00Z"
    assert await kb.alive(h) is False

    # Unready container -> NOT alive!
    core.deletion_timestamp = None
    core.ready = False
    assert await kb.alive(h) is False

    # Pod deleted (404) -> NOT alive!
    core.missing = True
    assert await kb.alive(h) is False

    # Now exercise the remote Backend incremental scan / upload / restore recipes through KubernetesBackend.
    local = LocalBackend(str(tmp_path / "boxes"))
    local_h1 = await local.create("k8s-inc-1", "python")
    local_h2 = await local.create("k8s-inc-2", "python")
    snaps = SnapshotStore(f"file://{tmp_path / 'snaps'}")
    snaps.base = f"file://{tmp_path / 'snaps'}/sandbox-snapshots"

    kb.python = local.python

    async def run_on(target_h):
        async def bridged(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
            return await local.run(target_h, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds)

        return bridged

    try:
        kb.run = await run_on(local_h1)
        await kb.put_file(h, "sub/a.txt", b"hello-k8s-incremental")
        # Put a symlink and FIFO directly in local_h1 to prove remote scan_work ignores both safely.
        os.symlink("/etc/hosts", os.path.join(local_h1["work"], "bad_link"))
        os.mkfifo(os.path.join(local_h1["work"], "bad_fifo"))

        scan1 = await kb.scan_work(h, {}, interim=False)
        assert [c["path"] for c in scan1["changed"]] == ["sub/a.txt"]
        entry = scan1["changed"][0]
        assert entry["sha256"] and entry["bytes"] == len(b"hello-k8s-incremental")

        # Upload blob via remote Backend.upload_work_file.
        blob_uri = snaps.blob_place("spc_1", 1, "ses_k1", entry["sha256"])
        ok = await kb.upload_work_file(
            h,
            "sub/a.txt",
            expected_sha=entry["sha256"],
            expected_size=entry["bytes"],
            expected_mtime_ns=entry["mtime_ns"],
            max_bytes=10_000_000,
            snapshots=snaps,
            uri=blob_uri,
            space="spc_1",
        )
        assert ok is True

        # Re-scan with known manifest -> 0 changes!
        known = {"sub/a.txt": entry}
        scan2 = await kb.scan_work(h, known, interim=False)
        assert scan2["changed"] == [] and scan2["deleted"] == [] and "sub/a.txt" in scan2["unchanged"]

        # Simulate pod eviction -> restore into brand-new pod (local_h2) via remote Backend.restore_work_file!
        kb.run = await run_on(local_h2)
        await kb.restore_work_file(
            h,
            "sub/a.txt",
            uri=blob_uri,
            sha256=entry["sha256"],
            mtime_ns=entry["mtime_ns"],
            mode=entry["mode"],
            snapshots=snaps,
        )
        assert await kb.get_file(h, "sub/a.txt") == b"hello-k8s-incremental"
        # mtime preserved across restore -> next scan sees 0 changes!
        scan3 = await kb.scan_work(h, known, interim=False)
        assert scan3["changed"] == [] and "sub/a.txt" in scan3["unchanged"]
    finally:
        await local.destroy(local_h1)
        await local.destroy(local_h2)
        await kb.destroy(h)


async def test_docker_and_kubernetes_list_sandboxes_and_cleanup_work_config(tmp_path):
    from sandbox_mcp.backends.base import ExecResult
    from sandbox_mcp.backends.docker import DockerBackend

    # Docker lists labeled containers and configures cleanup_work=True on supervisor quiet expiry.
    db = DockerBackend()
    assert db.runner_config({"container": "conclave-sbx-sbx_1"}).get("cleanup_work") is True
    # Only a real container may end every process it can see; on a shared machine that would be the user's own.
    assert db.runner_config({"container": "conclave-sbx-sbx_1"}).get("own_pids") is True
    assert "own_pids" not in LocalBackend(str(tmp_path)).runner_config({"work": str(tmp_path / "sbx_1" / "work")})

    async def fake_docker(*args, **kw):
        return ExecResult(0, "sbx_a\tconclave-sbx-sbx_a\nsbx_b\tconclave-sbx-sbx_b\n", "")

    db._docker = fake_docker
    assert await db.list_sandboxes() == [
        ("sbx_a", {"container": "conclave-sbx-sbx_a"}),
        ("sbx_b", {"container": "conclave-sbx-sbx_b"}),
    ]

    # Kubernetes lists labeled SandboxClaims and configures cleanup_work=True on supervisor quiet expiry.
    class ListCustom(FakeCustom):
        def list_namespaced_custom_object(self, group, version, ns, plural, label_selector=None):
            assert plural == "sandboxclaims" and label_selector == "conclave/sandbox"
            return {
                "items": [
                    {"metadata": {"name": "sbx-sbx_k9", "labels": {"conclave/sandbox": "sbx_k9"}}},
                ]
            }

    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(ListCustom(), FakeCore()))
    assert kb.runner_config({"claim": "sbx-sbx_k9", "namespace": "sandboxes"}).get("cleanup_work") is True
    assert kb.runner_config({"claim": "sbx-sbx_k9", "namespace": "sandboxes"}).get("own_pids") is True
    assert await kb.list_sandboxes() == [("sbx_k9", {"claim": "sbx-sbx_k9", "namespace": "sandboxes"})]


def test_kubernetes_concurrent_exec_and_rest_do_not_clobber_api_client(monkeypatch):
    """A27: kubernetes.stream.stream() monkey-patches api_client.call_api; concurrent execs and REST calls
    from multiple threads must each use an isolated ApiClient so the shared client is never hijacked or stuck."""
    import json
    import threading
    from concurrent.futures import ThreadPoolExecutor

    from kubernetes import client
    from kubernetes.stream import ws_client

    pod_json = json.dumps(
        {
            "apiVersion": "v1",
            "kind": "Pod",
            "metadata": {"name": "pool-abc", "namespace": "sandboxes"},
            "status": {
                "phase": "Running",
                "containerStatuses": [{"name": "executor", "ready": True, "restartCount": 0, "image": "x", "imageID": "y"}],
            },
        }
    ).encode()

    class FakeRESTResponse:
        def __init__(self, data: bytes):
            self.status = 200
            self.reason = "OK"
            self.data = data
            self.headers = {"content-type": "application/json"}

        def read(self):
            return self.data

        def getheaders(self):
            return self.headers

        def getheader(self, name, default=None):
            return self.headers.get(name.lower(), default)

    class FakeWS:
        def __init__(self, out: str):
            self._out = out
            self._open = True
            self.closed = False

        def is_open(self):
            return self._open

        def update(self, timeout=0):
            self._open = False

        def peek_stdout(self):
            return self._out

        def read_stdout(self):
            v, self._out = self._out, ""
            return v

        def peek_stderr(self):
            return ""

        def read_stderr(self):
            return ""

        @property
        def returncode(self):
            return 0

        def close(self):
            self.closed = True

    cfg = client.Configuration()
    cfg.host = "https://k8s.test"
    shared_api = client.ApiClient(configuration=cfg)
    shared_core = client.CoreV1Api(api_client=shared_api)
    orig_call_api = shared_api.call_api

    rest_calls: list[str] = []
    ws_urls: list[str] = []

    def fake_rest_request(method, url, headers=None, query_params=None, post_params=None, body=None, _request_timeout=None):
        rest_calls.append(url)
        return FakeRESTResponse(pod_json)

    monkeypatch.setattr(shared_api.rest_client, "request", fake_rest_request)

    # Deterministic overlap: t1 enters stream(), then t2 enters stream() and t3 calls alive(),
    # then t1 exits stream() BEFORE t2 exits stream(). On a shared ApiClient this both routes
    # t3's read_namespaced_pod through websocket_call AND leaves shared_api.call_api stuck forever.
    t1_in_ws = threading.Event()
    t2_in_ws = threading.Event()
    t1_done = threading.Event()
    t3_done = threading.Event()

    def scripted_ws_client(configuration, url, headers, capture_all, binary=False):
        ws_urls.append(url)
        if "exec" not in url:
            raise AssertionError(f"non-exec REST call hijacked by websocket_call: {url}")
        if "marker_t1" in url:
            t1_in_ws.set()
            assert t2_in_ws.wait(timeout=5), "t2 did not enter websocket_call"
            assert t3_done.wait(timeout=5), "t3 did not complete alive check"
            return FakeWS("from-t1")
        if "marker_t2" in url:
            t2_in_ws.set()
            assert t1_done.wait(timeout=5), "t1 did not finish before t2 exited"
            return FakeWS("from-t2")
        return FakeWS("ok")

    monkeypatch.setattr(ws_client, "WSClient", scripted_ws_client)

    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeCustom(), shared_core))
    handle = {"claim": "sbx-1", "sandbox": "pool-abc", "pod": "pool-abc", "namespace": "sandboxes"}

    errors: list[Exception] = []
    results: dict[str, object] = {}

    def run_t1():
        try:
            results["t1"] = kb._run_sync(handle, "echo marker_t1", timeout=5, stdin=None)
        except Exception as exc:  # noqa: BLE001
            errors.append(exc)
        finally:
            t1_done.set()

    def run_t2():
        try:
            assert t1_in_ws.wait(timeout=5)
            results["t2"] = kb._run_sync(handle, "echo marker_t2", timeout=5, stdin=None)
        except Exception as exc:  # noqa: BLE001
            errors.append(exc)

    def run_t3():
        try:
            assert t1_in_ws.wait(timeout=5)
            assert t2_in_ws.wait(timeout=5)
            results["alive_during"] = kb._alive_sync(handle)
        except Exception as exc:  # noqa: BLE001
            errors.append(exc)
        finally:
            t3_done.set()

    threads = [threading.Thread(target=fn) for fn in (run_t1, run_t2, run_t3)]
    for t in threads:
        t.start()
    for t in threads:
        t.join(timeout=10)
        assert not t.is_alive(), "thread deadlocked"

    assert not errors, f"concurrent calls failed: {errors!r}"
    assert results["t1"].exit_code == 0 and results["t1"].stdout == "from-t1"
    assert results["t2"].exit_code == 0 and results["t2"].stdout == "from-t2"
    assert results["alive_during"] is True
    # Shared ApiClient.call_api must still be intact and usable for REST after concurrent execs.
    assert shared_api.call_api == orig_call_api
    assert kb._alive_sync(handle) is True

    # Stress check: 16 concurrent execs + 16 concurrent alive() checks, verifying zero per-exec
    # RESTClientObject / PoolManager allocations and zero shared ApiClient.close() calls.
    new_rest_clients: list[int] = []
    orig_rest_init = client.rest.RESTClientObject.__init__

    def tracked_rest_init(self, configuration, *args, **kwargs):
        new_rest_clients.append(id(self))
        return orig_rest_init(self, configuration, *args, **kwargs)

    closed_clients: list[int] = []
    orig_close = client.ApiClient.close

    def tracked_close(self):
        closed_clients.append(id(self))
        return orig_close(self)

    monkeypatch.setattr(client.rest.RESTClientObject, "__init__", tracked_rest_init)
    monkeypatch.setattr(client.ApiClient, "close", tracked_close)
    monkeypatch.setattr(
        ws_client,
        "WSClient",
        lambda configuration, url, headers, capture_all, binary=False: (
            (_ for _ in ()).throw(AssertionError(f"REST hijacked: {url}")) if "exec" not in url else FakeWS("stress")
        ),
    )

    with ThreadPoolExecutor(max_workers=32) as pool:
        futs = [pool.submit(kb._run_sync, handle, f"echo {i}", 5, None) for i in range(16)]
        futs += [pool.submit(kb._alive_sync, handle) for _ in range(16)]
        for f in futs:
            res = f.result(timeout=10)
            if isinstance(res, bool):
                assert res is True
            else:
                assert res.exit_code == 0 and res.stdout == "stress"

    assert shared_api.call_api == orig_call_api
    assert new_rest_clients == [], f"expected zero new RESTClientObject pools during execs, got {len(new_rest_clients)}"
    assert closed_clients == [], "thread-local exec wrappers must not tear down the shared REST pool"


async def test_a26_docker_alive_and_check_mark_distinguish_definite_from_unknown():
    """A26: only definite answers (not found, exited, wrong marker) return False; timeouts and API errors must raise."""
    from sandbox_mcp.backends.base import ExecResult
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

    # Remote Backend.check_workspace_mark: definite ok/bad/ended vs indeterminate timeout/error.
    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeCustom(), FakeCore()))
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


async def test_a29_batched_transfer_chunked_k8s_put_and_security(tmp_path, monkeypatch):
    """A29: small files transfer in batched tar execs both ways with SHA-256 and path/link checks;
    large files keep streaming; Kubernetes write_stdin and put_file chunk large transfers."""
    import base64
    import hashlib
    import io
    import os
    import tarfile

    from kubernetes import client
    from kubernetes.stream import ws_client
    from sandbox_mcp.backends import base as base_mod
    from sandbox_mcp.backends.base import ExecResult
    from sandbox_mcp.snapshots import SnapshotStore

    # 1. KubernetesBackend._run_sync chunks large write_stdin frames instead of sending one giant WS message.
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
    kb_ws = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeCustom(), core))
    big_stdin = "A" * 200_000
    res = kb_ws._run_sync({"pod": "p1", "namespace": "sandboxes"}, "cat >/dev/null", 10, big_stdin)
    assert res.exit_code == 0
    assert len(ws_writes) >= 4, f"expected chunked write_stdin, got {len(ws_writes)} write(s)"
    assert all(len(w) <= 65_536 for w in ws_writes)
    assert "".join(ws_writes) == big_stdin

    # 2. Batched small-file save & restore on a remote Backend (KubernetesBackend bridged to LocalBackend)
    #    transfers 350 small files in a tiny number of execs (not 350-700 execs) + chunked put_file for large files.
    local = LocalBackend(str(tmp_path / "boxes"))
    h1 = await local.create("a29-src", "python")
    h2 = await local.create("a29-dst", "python")
    snaps = SnapshotStore(f"file://{tmp_path / 'snaps'}")
    snaps.base = f"file://{tmp_path / 'snaps'}/sandbox-snapshots"

    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeCustom(), FakeCore()))
    kb.python = local.python
    kh = {"claim": "sbx-a29", "sandbox": "pool-a29", "pod": "pool-a29", "namespace": "sandboxes"}
    exec_count = 0

    def bind_target(target_h):
        async def _run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
            nonlocal exec_count
            exec_count += 1
            return await local.run(target_h, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds)

        kb.run = _run

    try:
        # Chunked put_file for payload > PART_BYTES (use smaller PART_BYTES for fast test).
        monkeypatch.setattr(base_mod, "PART_BYTES", 32_000)
        bind_target(h1)
        exec_count = 0
        big_data = os.urandom(90_000)
        await kb.put_file(kh, "sub/big.bin", big_data)
        assert exec_count >= 3, f"expected chunked put_file execs, got {exec_count}"
        assert (tmp_path / "boxes" / "a29-src" / "work" / "sub" / "big.bin").read_bytes() == big_data
        # No leftover staging files under .conclave
        conclave_entries = list((tmp_path / "boxes" / "a29-src" / "work" / ".conclave").iterdir())
        assert not any(p.name.startswith(".put-") for p in conclave_entries)

        # Create 350 small files directly in src workspace.
        monkeypatch.setattr(base_mod, "PART_BYTES", 4_000_000)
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

        # Restore all 350 small files into clean sandbox h2 in a single batch exec.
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

        # mtime preserved across batched restore -> rescan sees 0 changes.
        known = {c["path"]: c for c in small_entries}
        rescan = await kb.scan_work(kh, known, interim=False)
        assert rescan["changed"] == [] and rescan["deleted"] == []

        # 3. Security checks on batched save arrival: wrong SHA-256 and link/escape tar members are rejected.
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
            [{"path": "a.txt", "sha256": good_sha, "bytes": len(good_bytes), "mtime_ns": 1, "mode": 0o644, "uri": sec_uri}],
            max_bytes=10_000_000,
            snapshots=snaps,
            space="spc_1",
        )
        assert sec_res[good_sha][0] != "ok"

        # 4. Security check on batched restore: refuses path traversal and symlink target in workspace.
        bind_target(h2)
        with pytest.raises(SandboxPathError):
            await kb.restore_work_files_batch(
                kh,
                [{"path": "../escape.txt", "uri": sec_uri, "sha256": good_sha, "bytes": 12, "mtime_ns": 1, "mode": 0o644}],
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


def test_a80_snapshot_store_s3_default_avoids_artifacts_prefix(monkeypatch):
    """A80: default S3 SnapshotStore base sits under top-level sandbox-snapshots/, never nested under artifacts/."""
    from sandbox_mcp.snapshots import SnapshotStore

    monkeypatch.delenv("CONCLAVE_SNAPSHOT_BASE", raising=False)
    s = SnapshotStore("s3://my-bucket/artifacts")
    assert s.base == "s3://my-bucket/sandbox-snapshots"
    s_trailing = SnapshotStore("s3://my-bucket/artifacts/")
    assert s_trailing.base == "s3://my-bucket/sandbox-snapshots"
    # Local file:// stores keep <base>/sandbox-snapshots, and explicit CONCLAVE_SNAPSHOT_BASE still wins.
    s_local = SnapshotStore("file:///tmp/art")
    assert s_local.base == "file:///tmp/art/sandbox-snapshots"
    monkeypatch.setenv("CONCLAVE_SNAPSHOT_BASE", "s3://custom-bucket/custom-snaps/")
    s_env = SnapshotStore("s3://my-bucket/artifacts")
    assert s_env.base == "s3://custom-bucket/custom-snaps"






async def test_a_command_that_prints_a_lot_sends_only_its_start_and_end(tmp_path):
    from sandbox_mcp.backends.base import KEEP_BYTES, MAX_OUTPUT

    b = LocalBackend(str(tmp_path))
    h = await b.create("loud", "python")
    try:
        loud = "echo first; head -c 30000000 /dev/zero | tr '\\0' x; echo; echo last; echo oops >&2; exit 7"
        r = await b.run_command(h, loud, 60)
        assert (r.exit_code, r.stderr, r.timed_out) == (7, "oops\n", False)
        assert len(r.stdout) < 2 * KEEP_BYTES + 100
        assert r.stdout.startswith("first\nxxx") and r.stdout.endswith("xxx\nlast\n") and "[clipped]" in r.stdout
        shown = r.clipped()["stdout"]
        assert MAX_OUTPUT <= len(shown) < MAX_OUTPUT + 100 and shown.endswith("last\n")

        # A short one comes through as it is: quotes, several lines, nothing to read on stdin, the work folder.
        r = await b.run_command(h, "printf '%s\\n' \"it's\" 'é'\npwd > where\ncat; test -s where", 30)
        assert (r.exit_code, r.stdout, r.stderr) == (0, "it's\né\n", "")
        exact = await b.run_command(h, f"head -c {2 * KEEP_BYTES} /dev/zero | tr '\\0' y", 30)
        assert exact.stdout == "y" * (2 * KEEP_BYTES)

        # Out of time while printing: still stopped, and it says what it printed up to then.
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
    from sandbox_mcp.backends import base, kubernetes
    from sandbox_mcp.backends.docker import DockerBackend

    assert base.MAX_STREAM_BYTES > base.MAX_EXPORT_BYTES * 4 / 3  # files come back as base64 through the same channel
    monkeypatch.setattr(base, "MAX_STREAM_BYTES", 1_000_000)
    monkeypatch.setattr(kubernetes, "MAX_STREAM_BYTES", 1_000_000)
    local = LocalBackend(str(tmp_path))
    h = await local.create("flood", "python")
    t0 = time.monotonic()
    try:
        r = await local.run(h, "yes", 60)
        assert (r.exit_code, r.stdout, r.stderr, r.timed_out) == (1, "", base.TOO_MUCH, False)
        r = await local.run(h, "yes >&2", 60)
        assert (r.exit_code, r.stderr) == (1, base.TOO_MUCH)
        fine = await local.run(h, "head -c 900000 /dev/zero | tr '\\0' z", 60)
        assert fine.exit_code == 0 and len(fine.stdout) == 900_000
    finally:
        await local.destroy(h)

    docker = tmp_path / "docker"
    docker.write_text("#!/bin/sh\nexec yes\n")
    docker.chmod(0o755)
    r = await DockerBackend("image", str(docker)).run({"container": "c"}, "yes", 60)
    assert (r.exit_code, r.stderr) == (1, base.TOO_MUCH)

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
    monkeypatch.setattr(kb, "_exec_core", lambda: (SimpleNamespace(connect_get_namespaced_pod_exec=None), lambda: None))
    r = await asyncio.wait_for(kb.run({"pod": "p", "namespace": "n"}, "yes", 60), 30)
    assert (r.exit_code, r.stderr, flood.frames, flood.closed) == (1, base.TOO_MUCH, 11, True)
    assert time.monotonic() - t0 < 30


async def test_fs_ops_error_messages_non_symlink_enotdir_and_non_ascii_mark(tmp_path):
    """L1/L2/L3: remote errors stay concise, file-in-the-way raises RuntimeError (not path escape), non-ASCII mark -> False."""
    import os
    from pathlib import Path

    from sandbox_mcp.backends import base
    from sandbox_mcp.backends.base import Backend

    local = LocalBackend(str(tmp_path))
    h = await local.create("errcheck", "python")
    try:
        work = Path(h["work"])
        # L1 & L2: writing under a regular file raises RuntimeError with concise error text (not SandboxPathError)
        await local.put_file(h, "blocker", b"plain")
        with pytest.raises(RuntimeError, match="FileExistsError|NotADirectoryError"):
            await local.put_file(h, "blocker/child.txt", b"small")

        # Multi-part put_file (> PART_BYTES) through place_file also raises RuntimeError for a regular-file blocker,
        # while a symlink parent still raises SandboxPathError.
        orig_part = base.PART_BYTES
        base.PART_BYTES = 16
        try:
            with pytest.raises(RuntimeError, match="NotADirectoryError|FileExistsError"):
                await local.put_file(h, "blocker/big.txt", b"x" * 64)
            os.symlink("/tmp", work / "symdir")
            with pytest.raises(SandboxPathError):
                await local.put_file(h, "symdir/big.txt", b"x" * 64)
        finally:
            base.PART_BYTES = orig_part

        # L3: non-ASCII workspace_mark returns False instead of crashing with TypeError in hmac.compare_digest
        mark_file = work / ".conclave" / "workspace_mark"
        mark_file.parent.mkdir(parents=True, exist_ok=True)
        mark_file.write_bytes("café\n".encode())
        assert await local.check_workspace_mark(h, "expected") is False
        assert await Backend.check_workspace_mark(local, h, "expected") is False
    finally:
        await local.destroy(h)
