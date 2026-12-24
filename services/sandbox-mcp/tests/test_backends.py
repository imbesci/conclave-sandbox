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
