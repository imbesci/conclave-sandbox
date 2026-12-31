from datetime import timedelta

import pytest
from sandbox_mcp.backends import SandboxPathError, safe_path
from sandbox_mcp.backends.kubernetes import claim_manifest, parse_pools
from sandbox_mcp.backends.local.backend import LocalBackend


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
    assert m["spec"]["lifecycle"]["shutdownPolicy"] == "Delete" and m["spec"]["lifecycle"][
        "shutdownTime"
    ].endswith("Z")
    assert m["metadata"]["labels"]["conclave/sandbox"] == "sbx_1"


def test_parse_pools():
    assert parse_pools("python=conclave-python, analytics=conclave-analytics") == {
        "python": "conclave-python",
        "analytics": "conclave-analytics",
    }
