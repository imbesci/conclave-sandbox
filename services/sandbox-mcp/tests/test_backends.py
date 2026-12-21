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
    blob = bytes(range(256)) * 50
    await b.put_file(h, "x/y.bin", blob)
    assert await b.get_file(h, "x/y.bin") == blob
    assert {"path": "x/y.bin", "type": "file", "bytes": len(blob)} in await b.list_files(h)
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
