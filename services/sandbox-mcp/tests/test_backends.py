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


async def test_docker_and_kubernetes_list_sandboxes_and_cleanup_work_config():
    from sandbox_mcp.backends.base import ExecResult
    from sandbox_mcp.backends.docker import DockerBackend

    # Docker lists labeled containers and configures cleanup_work=True on supervisor quiet expiry.
    db = DockerBackend()
    assert db.runner_config({"container": "conclave-sbx-sbx_1"}).get("cleanup_work") is True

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

    # Stress check: 16 concurrent execs + 16 concurrent alive() checks, tracking ApiClient.close().
    closed_clients: list[int] = []
    orig_close = client.ApiClient.close

    def tracked_close(self):
        closed_clients.append(id(self))
        return orig_close(self)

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
    assert len(closed_clients) == 16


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


