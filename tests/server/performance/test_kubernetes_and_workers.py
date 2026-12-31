from __future__ import annotations

import asyncio
import contextlib
import os
import threading
import time
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest


def test_kubernetes_exec_reuses_thread_local_api_client_and_fast_backoff(monkeypatch):
    from kubernetes import client
    from sandbox_mcp.backends.kubernetes import KubernetesBackend

    cfg = client.Configuration()
    cfg.host = "https://k8s.test"
    shared_api = client.ApiClient(configuration=cfg)
    shared_core = client.CoreV1Api(api_client=shared_api)
    kb = KubernetesBackend(
        namespace="sandboxes", pools={"python": "conclave-python"}, api=(MagicMock(), shared_core)
    )

    c1, rel1 = kb._exec_core()
    c2, rel2 = kb._exec_core()
    rel1()
    rel2()
    assert c1 is c2
    assert c1.api_client is not shared_api
    assert c1.api_client.rest_client is shared_api.rest_client

    other: list[object] = []

    def _other_thread():
        co, relo = kb._exec_core()
        relo()
        other.append(co)

    t = threading.Thread(target=_other_thread)
    t.start()
    t.join(timeout=5)
    assert len(other) == 1
    assert other[0] is not c1
    assert other[0].api_client is not c1.api_client
    assert other[0].api_client.rest_client is shared_api.rest_client

    sleeps: list[float] = []
    monkeypatch.setattr(time, "sleep", lambda s: sleeps.append(s))

    class PollCustom:
        def __init__(self):
            self.n = 0

        def create_namespaced_custom_object(self, *args):
            pass

        def get_namespaced_custom_object(self, group, version, ns, plural, name):
            if plural == "sandboxclaims":
                self.n += 1
                return {"status": {"sandbox": {"name": "pod-1"}}} if self.n >= 4 else {"status": {}}
            return {"status": {"selector": "app=sbx"}}

    class ReadyCore:
        def list_namespaced_pod(self, ns, label_selector):
            pod = SimpleNamespace(
                metadata=SimpleNamespace(name="pod-1"),
                status=SimpleNamespace(phase="Running", container_statuses=[SimpleNamespace(ready=True)]),
            )
            return SimpleNamespace(items=[pod])

    kb2 = KubernetesBackend(
        namespace="sandboxes", pools={"python": "conclave-python"}, api=(PollCustom(), ReadyCore())
    )
    h = kb2._create_sync("sbx_fast", "conclave-python")
    assert h["pod"] == "pod-1"
    assert sleeps == [pytest.approx(0.05), pytest.approx(0.1), pytest.approx(0.2)]


async def test_run_in_fresh_thread_event_completion_no_busy_poll(monkeypatch):
    from sandbox_mcp.export_checks import cancelling

    sleep_calls: list[float] = []
    orig_sleep = asyncio.sleep

    async def spy_sleep(delay, *args, **kwargs):
        sleep_calls.append(delay)
        return await orig_sleep(delay, *args, **kwargs)

    monkeypatch.setattr(asyncio, "sleep", spy_sleep)

    seen_threads: list[threading.Thread] = []

    def work(x: int) -> int:
        seen_threads.append(threading.current_thread())
        return x * 3

    for i in range(5):
        assert await cancelling._run_in_fresh_thread(work, i) == i * 3
        seen_threads[-1].join(timeout=1.0)
        assert not seen_threads[-1].is_alive()

    assert sleep_calls == [], f"expected zero asyncio.sleep polls in _run_in_fresh_thread, got {sleep_calls}"
    assert len({id(t) for t in seen_threads}) == 5

    orig_join = threading.Thread.join
    loop_joins: list[str] = []

    def _forbid_loop_join(self, timeout=None):
        loop_joins.append(self.name)
        return orig_join(self, timeout=timeout)

    monkeypatch.setattr(threading.Thread, "join", _forbid_loop_join)
    assert await cancelling._run_in_fresh_thread(lambda: 99) == 99
    assert loop_joins == [], f"expected zero blocking thread.join calls on event loop, got {loop_joins}"

    with pytest.raises(ValueError, match="bad"):
        await cancelling._run_in_fresh_thread(lambda: (_ for _ in ()).throw(ValueError("bad")))
    with pytest.raises(RuntimeError, match="StopIteration"):
        await cancelling._run_in_fresh_thread(lambda: (_ for _ in ()).throw(StopIteration()))


async def test_prebaked_fs_ops_and_office_worker_fast_path_and_fallback(tmp_path: Path, monkeypatch):
    from sandbox_mcp.backends.base import prebaked as base_prebaked
    from sandbox_mcp.backends.local.backend import LocalBackend
    from sandbox_mcp.office_worker import actions, in_sandbox
    from sandbox_mcp.office_worker import limits as office_worker_limits
    from sandbox_mcp.shipped_source import shipped_source

    prebaked = tmp_path / "prebaked"
    pkg_dir = prebaked / "sandbox_mcp"
    pkg_dir.mkdir(parents=True)

    (prebaked / "fs_ops.py").write_text(shipped_source("sandbox_mcp.backends.fs_ops"))
    (pkg_dir / "__init__.py").write_text("", encoding="utf-8")
    for fname in office_worker_limits._OFFICE_MODULES:
        (pkg_dir / fname).write_text(shipped_source(f"sandbox_mcp.{Path(fname).stem}"))
    os.chmod(pkg_dir, 0o555)
    os.chmod(prebaked, 0o555)

    monkeypatch.setenv("CONCLAVE_SANDBOX_LOCAL_NET", "allow")
    local = LocalBackend(str(tmp_path / "boxes"))
    h1 = await local.create("pb1", "python")
    h2 = await local.create("pb2", "python")
    try:
        recorded_stdins: list[str] = []
        orig_run = local.run

        async def recording_run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
            recorded_stdins.append(stdin or "")
            return await orig_run(
                handle, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds
            )

        local.run = recording_run

        monkeypatch.delenv("CONCLAVE_SANDBOX_PREBAKED_DIR", raising=False)
        recorded_stdins.clear()
        await local.put_file(h1, "optin.txt", b"opt-in check")
        assert len(recorded_stdins) == 1 and len(recorded_stdins[0]) > 10_000
        assert await local.get_file(h1, "optin.txt") == b"opt-in check"

        monkeypatch.setenv("CONCLAVE_SANDBOX_PREBAKED_DIR", str(prebaked))
        if os.geteuid() != 0:
            recorded_stdins.clear()
            await local.put_file(h1, "nonroot.txt", b"fallback nonroot")
            assert len(recorded_stdins) == 2
            assert len(recorded_stdins[-1]) > 10_000
            k1 = base_prebaked._sandbox_latch_key(h1)
            k2 = base_prebaked._sandbox_latch_key(h2)
            assert local._prebaked_fs_latch[k1] is False
            assert k2 not in local._prebaked_fs_latch

            recorded_stdins.clear()
            res_nr = await in_sandbox.run_office_in_executor(
                local,
                h1,
                "create",
                params={"format": "xlsx", "title": "NonRoot", "tables": [{"columns": ["A"], "rows": [[1]]}]},
                provenance=actions.DeliverableProvenance(
                    space_id="sp", epoch=1, task_id="t", root_task_id="t", sources=[]
                ),
            )
            assert res_nr["ok"] is True
            assert any("code_b64" in s for s in recorded_stdins)
            assert local._prebaked_office_latch[k1] is False
            assert k2 not in local._prebaked_office_latch

        shim = (
            "import os as _o\n"
            "_ol,_of=_o.lstat,_o.fstat\n"
            "class _S:\n"
            " def __init__(self,s):self._s=s;self.st_uid=0;self.st_mode=s.st_mode&~0o022\n"
            " def __getattr__(self,k):return getattr(self._s,k)\n"
            "_o.lstat=lambda p,*a,**k:_S(_ol(p,*a,**k))\n"
            "_o.fstat=lambda f,*a,**k:_S(_of(f,*a,**k))\n"
        )

        async def root_sim_run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
            recorded_stdins.append(stdin or "")
            patched = script.replace("import hashlib,", shim + "import hashlib,", 1)
            return await orig_run(
                handle, patched, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds
            )

        local.run = root_sim_run
        recorded_stdins.clear()
        await local.put_file(h2, "hi.txt", b"hello prebaked")
        assert len(recorded_stdins) == 1 and len(recorded_stdins[0]) < 500
        assert local._prebaked_fs_latch[base_prebaked._sandbox_latch_key(h2)] is True
        assert await local.get_file(h2, "hi.txt") == b"hello prebaked"

        recorded_stdins.clear()
        res_ok = await in_sandbox.run_office_in_executor(
            local,
            h2,
            "create",
            params={"format": "xlsx", "title": "Prebaked", "tables": [{"columns": ["A"], "rows": [[1]]}]},
            provenance=actions.DeliverableProvenance(
                space_id="sp", epoch=1, task_id="t", root_task_id="t", sources=[]
            ),
        )
        assert res_ok["ok"] is True and res_ok["data"][:4] == b"PK\x03\x04"
        assert (
            len(recorded_stdins) == 1
            and "code_b64" not in recorded_stdins[0]
            and len(recorded_stdins[0]) < 2_000
        )
        assert local._prebaked_office_latch[base_prebaked._sandbox_latch_key(h2)] is True

        os.chmod(prebaked, 0o755)
        os.chmod(pkg_dir, 0o755)
        (prebaked / "fs_ops.py").write_bytes((prebaked / "fs_ops.py").read_bytes() + b"\n# tampered\n")
        (pkg_dir / "office.py").write_bytes((pkg_dir / "office.py").read_bytes() + b"\n# tampered\n")
        os.chmod(pkg_dir, 0o555)
        os.chmod(prebaked, 0o555)
        local._prebaked_fs_latch.clear()
        local._prebaked_office_latch.clear()

        recorded_stdins.clear()
        await local.put_file(h2, "fb.txt", b"fallback works")
        assert any(len(s) > 10_000 for s in recorded_stdins)
        assert local._prebaked_fs_latch[base_prebaked._sandbox_latch_key(h2)] is False

        recorded_stdins.clear()
        res_fb = await in_sandbox.run_office_in_executor(
            local,
            h2,
            "create",
            params={"format": "xlsx", "title": "Fallback", "tables": [{"columns": ["A"], "rows": [[2]]}]},
            provenance=actions.DeliverableProvenance(
                space_id="sp", epoch=1, task_id="t", root_task_id="t", sources=[]
            ),
        )
        assert res_fb["ok"] is True and any("code_b64" in s for s in recorded_stdins)
        assert local._prebaked_office_latch[base_prebaked._sandbox_latch_key(h2)] is False
    finally:
        with contextlib.suppress(OSError):
            os.chmod(prebaked, 0o755)
            os.chmod(pkg_dir, 0o755)
        await local.destroy(h1)
        await local.destroy(h2)


def test_pptx_render_fast_bounded_preview_image():
    from PIL import Image, ImageDraw
    from sandbox_mcp.pptx_render.encoding import _encode_bounded_preview_image
    from sandbox_mcp.pptx_render.limits import _MAX_OUTPUT_IMAGE_BYTES

    clean = Image.new("RGB", (1200, 675), (255, 255, 255))
    draw = ImageDraw.Draw(clean)
    draw.rectangle((40, 40, 1160, 120), fill=(30, 63, 158))
    data_c, mime_c, wc, hc = _encode_bounded_preview_image(clean, Image)
    assert mime_c == "image/png" and len(data_c) <= 190_000 and (wc, hc) == (1200, 675)

    noisy = Image.frombytes("RGB", (1200, 675), os.urandom(1200 * 675 * 3))
    data_n, mime_n, wn, hn = _encode_bounded_preview_image(noisy, Image)
    assert mime_n == "image/jpeg" and len(data_n) <= _MAX_OUTPUT_IMAGE_BYTES and wn > 0 and hn > 0

    huge_noisy = Image.frombytes("RGB", (2400, 1350), os.urandom(2400 * 1350 * 3))
    data_h, mime_h, wh, hh = _encode_bounded_preview_image(huge_noisy, Image)
    assert mime_h == "image/jpeg" and len(data_h) <= _MAX_OUTPUT_IMAGE_BYTES and wh > 0 and hh > 0


def test_store_iam_token_cache_and_pool_toggle(monkeypatch):
    import boto3
    from sandbox_mcp.store import connections

    connections._rds_client.cache_clear()
    with connections._IAM_TOKEN_LOCK:
        connections._IAM_TOKEN_CACHE.clear()

    rds_clients = 0
    token_calls = 0

    class FakeRDS:
        def generate_db_auth_token(self, host, port, user, region):
            nonlocal token_calls
            token_calls += 1
            return f"tok-{token_calls}-{host}"

    def fake_client(service: str, **kwargs):
        nonlocal rds_clients
        assert service == "rds"
        rds_clients += 1
        return FakeRDS()

    monkeypatch.setattr(boto3, "client", fake_client)
    monkeypatch.setenv("CONCLAVE_STORE_IAM", "1")
    monkeypatch.setenv("AWS_REGION", "us-east-1")
    try:
        url = "postgresql://conclave_sandbox_mcp@db.internal:5432/conclave_sandbox"
        kw1 = connections._iam_kwargs_sync(url)
        kw2 = connections._iam_kwargs_sync(url)
        assert kw1 == kw2 == {"password": "tok-1-db.internal", "sslmode": "require"}
        assert rds_clients == 1 and token_calls == 1

        monkeypatch.setenv("CONCLAVE_SANDBOX_DB_POOL", "0")
        assert connections._pooling_enabled() is False
        monkeypatch.setenv("CONCLAVE_SANDBOX_DB_POOL", "1")
        assert connections._pooling_enabled() is True
    finally:
        connections._rds_client.cache_clear()
        with connections._IAM_TOKEN_LOCK:
            connections._IAM_TOKEN_CACHE.clear()
