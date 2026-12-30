"""Targeted pure unit tests for root-cause performance optimizations (zero Postgres required)."""

from __future__ import annotations

import asyncio
import contextlib
import hashlib
import io
import os
import shutil
import threading
import time
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest


# ---------------------------------------------------------------------------
# 1. S3 singleton client, batch delete_objects (up to 1,000 keys), & same-bucket copy_object
# ---------------------------------------------------------------------------
async def test_s3_singleton_client_batch_delete_and_same_bucket_copy(monkeypatch):
    import boto3
    from sandbox_mcp import snapshots as snap_mod
    from sandbox_mcp.snapshots import SnapshotMissing, SnapshotStore

    snap_mod._s3_client.cache_clear()
    created_clients: list[dict] = []

    class FakeS3Client:
        def __init__(self) -> None:
            self.head_calls: list[tuple[str, str]] = []
            self.delete_batches: list[tuple[str, list[str]]] = []
            self.copy_calls: list[dict] = []
            self.get_calls: list[tuple[str, str]] = []
            self.upload_calls: list[tuple[str, str]] = []
            self.retire_calls: list[tuple[str, str]] = []
            self.fail_keys: set[str] = set()
            self.missing_copy_keys: set[str] = set()
            self.head_response: dict = {"ContentLength": 5}
            self.objects: dict[str, bytes] = {}

        def head_object(self, *, Bucket: str, Key: str, **kwargs):
            self.head_calls.append((Bucket, Key))
            return dict(self.head_response)

        def get_object(self, *, Bucket: str, Key: str):
            self.get_calls.append((Bucket, Key))
            return {"Body": io.BytesIO(self.objects[Key])}

        def upload_fileobj(self, Fileobj, Bucket: str, Key: str, **kwargs):
            self.upload_calls.append((Bucket, Key))
            self.objects[Key] = Fileobj.read()

        def delete_objects(self, *, Bucket: str, Delete: dict):
            keys = [o["Key"] for o in Delete["Objects"]]
            self.delete_batches.append((Bucket, keys))
            deleted = [{"Key": k} for k in keys if k not in self.fail_keys]
            errors = [
                {"Key": k, "Code": "InternalError", "Message": "transient"}
                for k in keys
                if k in self.fail_keys
            ]
            return {"Deleted": deleted, "Errors": errors}

        def copy_object(self, **kwargs):
            self.copy_calls.append(kwargs)
            src_key = kwargs["CopySource"]["Key"]
            if src_key in self.missing_copy_keys:
                err = RuntimeError("NoSuchKey")
                err.response = {"Error": {"Code": "NoSuchKey"}}  # type: ignore[attr-defined]
                raise err
            return {"CopyObjectResult": {"ETag": '"abc"'}}

        def put_object_tagging(self, *, Bucket: str, Key: str, Tagging: dict):
            self.retire_calls.append((Bucket, Key))

    fake_client = FakeS3Client()

    def fake_boto_client(service: str, **kwargs):
        created_clients.append({"service": service, "config": kwargs.get("config")})
        assert service == "s3"
        return fake_client

    monkeypatch.setattr(boto3, "client", fake_boto_client)
    monkeypatch.delenv("CONCLAVE_SNAPSHOT_BASE", raising=False)

    try:
        store = SnapshotStore("s3://my-bucket/artifacts")
        assert store.base == "s3://my-bucket/sandbox-snapshots"

        # Singleton S3 client is instantiated ONCE with max_pool_connections=64 across many calls.
        sha = hashlib.sha256(b"hello").hexdigest()
        u1 = store.blob_place("sp_1", 1, "ses_1", sha, nonce="000000000001")
        u2 = store.blob_place("sp_1", 1, "ses_2", sha, nonce="000000000002")
        assert await store.exists(u1) is True
        await store.retire(u1)
        assert len(created_clients) == 1
        assert created_clients[0]["config"].max_pool_connections == 64

        # Batch delete_many splits 2,350 keys into 3 delete_objects calls (1000, 1000, 350)
        # and isolates per-key S3 Errors without dropping failed keys into `deleted`.
        uris = [
            f"{store.base}/sp_1/e1/ses_1/blobs/{sha}-{i:012x}"
            for i in range(2350)
        ]
        fail_uri = uris[1500]
        fail_key = fail_uri.removeprefix("s3://my-bucket/")
        fake_client.fail_keys.add(fail_key)

        # delete_many handles per-URI _ours() failures without aborting valid URIs in the batch!
        deleted, failed = await store.delete_many([*uris, "s3://evil-bucket/outside/blob"])
        assert len(fake_client.delete_batches) == 3
        assert sorted(len(b[1]) for b in fake_client.delete_batches) == [350, 1000, 1000]
        assert len(deleted) == 2349
        assert fail_uri not in deleted
        assert len(failed) == 2
        assert {u for u, _ in failed} == {fail_uri, "s3://evil-bucket/outside/blob"}

        # Same-bucket S3 copy uses server-side copy_object + HEAD verification (ContentLength + ChecksumSHA256).
        import base64

        sha_b64 = base64.b64encode(bytes.fromhex(sha)).decode("ascii")
        fake_client.objects[u1.removeprefix("s3://my-bucket/")] = b"hello"
        fake_client.head_response = {"ContentLength": 5, "ChecksumSHA256": sha_b64}
        total = await store.copy(u1, u2, "sp_1", sha, expected_bytes=5)
        assert total == 5
        assert len(fake_client.copy_calls) == 1
        assert len(fake_client.get_calls) == 0
        cc = fake_client.copy_calls[0]
        assert cc["Bucket"] == "my-bucket"
        assert cc["ServerSideEncryption"] == "aws:kms"
        assert cc["SSEKMSEncryptionContext"]

        # ContentLength mismatch on HEAD falls back cleanly to verified streaming copy!
        fake_client.head_response = {"ContentLength": 999, "ChecksumSHA256": sha_b64}
        total_fb1 = await store.copy(u1, u2, "sp_1", sha, expected_bytes=5)
        assert total_fb1 == 5 and len(fake_client.get_calls) == 1 and len(fake_client.upload_calls) == 1

        # ChecksumSHA256 mismatch on HEAD also falls back to verified streaming copy!
        bad_b64 = base64.b64encode(b"\x00" * 32).decode("ascii")
        fake_client.head_response = {"ContentLength": 5, "ChecksumSHA256": bad_b64}
        total_fb2 = await store.copy(u1, u2, "sp_1", sha, expected_bytes=5)
        assert total_fb2 == 5 and len(fake_client.get_calls) == 2 and len(fake_client.upload_calls) == 2

        # Missing source raises SnapshotMissing on 404/NoSuchKey.
        fake_client.missing_copy_keys.add(u1.removeprefix("s3://my-bucket/"))
        with pytest.raises(SnapshotMissing):
            await store.copy(u1, u2, "sp_1", sha, expected_bytes=5)
    finally:
        snap_mod._s3_client.cache_clear()


# ---------------------------------------------------------------------------
# 2. Single-pass OOXML verify + DLP scan (opens ZipFile ONCE total)
# ---------------------------------------------------------------------------
def test_single_pass_office_verify_and_dlp_opens_zip_once(monkeypatch):
    from sandbox_mcp import office as office_mod
    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.office import DeliverableProvenance, create_xlsx

    prov = DeliverableProvenance(
        space_id="sp_perf",
        epoch=2,
        task_id="tsk_1",
        root_task_id="tsk_root",
        sources=["store1:row-1"],
    )
    out_bytes, _ = create_xlsx(
        title="Single Pass Test",
        tables=[{"name": "Summary", "columns": ["Metric", "Value"], "rows": [["Revenue", 100.0]]}],
        provenance=prov,
    )

    open_count = 0
    orig_zipfile = zipfile.ZipFile

    class CountingZipFile(orig_zipfile):
        def __init__(self, *args, **kwargs):
            nonlocal open_count
            open_count += 1
            super().__init__(*args, **kwargs)

    monkeypatch.setattr(office_mod.zipfile, "ZipFile", CountingZipFile)
    monkeypatch.setattr(srv_mod.zipfile, "ZipFile", CountingZipFile)

    blocked = srv_mod._verify_and_scan_office_output(
        out_bytes,
        original_bytes=None,
        fmt="xlsx",
        expected_provenance=prov,
        extra_regex="",
    )
    assert blocked is None
    assert open_count == 1, f"expected single ZipFile open for verify + DLP, got {open_count}"

    # Verify DLP still catches credentials embedded in XML parts when scanning preloaded parts!
    open_count = 0
    blocked_custom = srv_mod._verify_and_scan_office_output(
        out_bytes,
        original_bytes=None,
        fmt="xlsx",
        expected_provenance=prov,
        extra_regex="Single Pass Test",
    )
    assert blocked_custom is not None and "blocked export policy" in blocked_custom
    assert open_count == 1

    # Verify AWS key inside an XML part is caught via preloaded_parts with zero extra ZipFile opens.
    buf = io.BytesIO()
    with orig_zipfile(io.BytesIO(out_bytes), "r") as zin, orig_zipfile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw = zin.read(info.filename)
            if info.filename == "xl/sharedStrings.xml":
                raw = raw.replace(b"Revenue", b"AKIAIOSFODNN7EXAMPLE")
            zout.writestr(info, raw)
    open_count = 0
    blocked_cred = srv_mod._verify_and_scan_office_output(
        buf.getvalue(),
        original_bytes=None,
        fmt="xlsx",
        expected_provenance=prov,
        extra_regex="",
    )
    assert blocked_cred is not None and "credential" in blocked_cred.lower()
    assert open_count == 1

    # Regression (a): Forged file_size hiding an AWS key past declared size MUST be caught (M-2)!
    import codecs
    import struct
    import zlib

    def _forge_truncated_file_size(zip_bytes: bytes, target_name: str, extra_tail: bytes) -> bytes:
        with orig_zipfile(io.BytesIO(zip_bytes), "r") as zin:
            entries = [(inf.filename, zin.read(inf.filename)) for inf in zin.infolist()]
        out_buf = io.BytesIO()
        cd_records: list[bytes] = []
        for fname, raw_data in entries:
            offset = out_buf.tell()
            if fname == target_name:
                full_data = raw_data + extra_tail
                comp = zlib.compressobj(level=6, method=zlib.DEFLATED, wbits=-zlib.MAX_WBITS)
                cdata = comp.compress(full_data) + comp.flush()
                # Forge declared file_size & CRC to match ONLY the clean prefix `raw_data`!
                declared_size = len(raw_data)
                declared_crc = zlib.crc32(raw_data) & 0xFFFFFFFF
            else:
                comp = zlib.compressobj(level=6, method=zlib.DEFLATED, wbits=-zlib.MAX_WBITS)
                cdata = comp.compress(raw_data) + comp.flush()
                declared_size = len(raw_data)
                declared_crc = zlib.crc32(raw_data) & 0xFFFFFFFF
            fn_b = fname.encode("utf-8")
            lfh = struct.pack(
                "<4sHHHHHIIIHH",
                b"PK\x03\x04", 20, 0, 8, 0, 0, declared_crc, len(cdata), declared_size, len(fn_b), 0,
            )
            out_buf.write(lfh + fn_b + cdata)
            cdh = struct.pack(
                "<4sHHHHHHIIIHHHHHII",
                b"PK\x01\x02", 20, 20, 0, 8, 0, 0, declared_crc, len(cdata), declared_size,
                len(fn_b), 0, 0, 0, 0, 0, offset,
            )
            cd_records.append(cdh + fn_b)
        cd_offset = out_buf.tell()
        cd_blob = b"".join(cd_records)
        out_buf.write(cd_blob)
        eocd = struct.pack(
            "<4sHHHHIIH",
            b"PK\x05\x06", 0, 0, len(entries), len(entries), len(cd_blob), cd_offset, 0,
        )
        out_buf.write(eocd)
        return out_buf.getvalue()

    forged_bytes = _forge_truncated_file_size(out_bytes, "xl/sharedStrings.xml", b"<!-- AKIAIOSFODNN7EXAMPLE -->")
    open_count = 0
    with pytest.raises(ValueError, match="declared file_size does not match decompressed stream"):
        srv_mod._verify_and_scan_office_output(
            forged_bytes, original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
        )
    assert open_count == 1

    # Regression (b): UTF-32-BOM entry comment (and archive comment / extra field) holding a credential MUST be caught!
    utf32_secret = codecs.BOM_UTF32_LE + "AKIAIOSFODNN7EXAMPLE".encode("utf-32-le")

    buf_ic = io.BytesIO()
    with orig_zipfile(io.BytesIO(out_bytes), "r") as zin, orig_zipfile(buf_ic, "w", zipfile.ZIP_DEFLATED) as zout:
        for i, info in enumerate(zin.infolist()):
            raw = zin.read(info.filename)
            new_info = zipfile.ZipInfo(info.filename)
            new_info.compress_type = zipfile.ZIP_DEFLATED
            if i == 0:
                new_info.comment = utf32_secret
            zout.writestr(new_info, raw)
    open_count = 0
    blocked_ic = srv_mod._verify_and_scan_office_output(
        buf_ic.getvalue(), original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
    )
    assert blocked_ic is not None and "credential" in blocked_ic.lower()
    assert open_count == 1

    buf_ac = io.BytesIO()
    with orig_zipfile(io.BytesIO(out_bytes), "r") as zin, orig_zipfile(buf_ac, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            zout.writestr(info.filename, zin.read(info.filename))
        zout.comment = utf32_secret
    open_count = 0
    blocked_ac = srv_mod._verify_and_scan_office_output(
        buf_ac.getvalue(), original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
    )
    assert blocked_ac is not None and "credential" in blocked_ac.lower()
    assert open_count == 1

    # Regression (c): Stored entry containing `junk + inner.zip + trailing bytes` MUST be caught!
    inner_buf = io.BytesIO()
    with orig_zipfile(inner_buf, "w", zipfile.ZIP_DEFLATED) as inner_z:
        inner_z.writestr("secret.txt", b"AKIAIOSFODNN7EXAMPLE")
    poly_entry = b"JUNK_PREFIX_BYTES" + inner_buf.getvalue() + b"TRAILING_NON_NUL_BYTES"

    buf_nested = io.BytesIO()
    with orig_zipfile(io.BytesIO(out_bytes), "r") as zin, orig_zipfile(buf_nested, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            zout.writestr(info.filename, zin.read(info.filename))
        stored_info = zipfile.ZipInfo("xl/media/blob.png")
        stored_info.compress_type = zipfile.ZIP_STORED
        zout.writestr(stored_info, poly_entry)
    open_count = 0
    blocked_nested = srv_mod._verify_and_scan_office_output(
        buf_nested.getvalue(), original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
    )
    assert blocked_nested is not None and "export refused" in blocked_nested.lower()
    # Outer ZIP opens once via verify_office_output_invariants; nested archive triggers _scan_payload!
    assert open_count <= 2


# ---------------------------------------------------------------------------
# 3. Kubernetes thread-local ApiClient reuse & fast exponential backoff
# ---------------------------------------------------------------------------
def test_kubernetes_exec_reuses_thread_local_api_client_and_fast_backoff(monkeypatch):
    from kubernetes import client
    from sandbox_mcp.backends.kubernetes import KubernetesBackend

    cfg = client.Configuration()
    cfg.host = "https://k8s.test"
    shared_api = client.ApiClient(configuration=cfg)
    shared_core = client.CoreV1Api(api_client=shared_api)
    kb = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(MagicMock(), shared_core))

    # Same thread gets the exact same CoreV1Api + ApiClient wrapper sharing the parent's REST pool.
    c1, rel1 = kb._exec_core()
    c2, rel2 = kb._exec_core()
    rel1()
    rel2()
    assert c1 is c2
    assert c1.api_client is not shared_api
    assert c1.api_client.rest_client is shared_api.rest_client

    # A different thread gets its own isolated ApiClient wrapper (still sharing the same REST pool).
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
    assert other[0].api_client is not c1.api_client  # type: ignore[attr-defined]
    assert other[0].api_client.rest_client is shared_api.rest_client  # type: ignore[attr-defined]

    # _create_sync uses fast exponential backoff (50ms -> 100ms -> 200ms) instead of fixed 500ms sleeps.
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

    kb2 = KubernetesBackend(namespace="sandboxes", pools={"python": "conclave-python"}, api=(PollCustom(), ReadyCore()))
    h = kb2._create_sync("sbx_fast", "conclave-python")
    assert h["pod"] == "pod-1"
    assert sleeps == [pytest.approx(0.05), pytest.approx(0.1), pytest.approx(0.2)]


# ---------------------------------------------------------------------------
# 4. _run_in_fresh_thread uses asyncio.Event completion (no asyncio.sleep(0.001) polling)
# ---------------------------------------------------------------------------
async def test_run_in_fresh_thread_event_completion_no_busy_poll(monkeypatch):
    from sandbox_mcp import server as srv_mod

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
        assert await srv_mod._run_in_fresh_thread(work, i) == i * 3
        seen_threads[-1].join(timeout=1.0)
        assert not seen_threads[-1].is_alive()

    assert sleep_calls == [], f"expected zero asyncio.sleep polls in _run_in_fresh_thread, got {sleep_calls}"
    assert len({id(t) for t in seen_threads}) == 5

    # Verify _run_in_fresh_thread does NOT call blocking thread.join() on the event loop!
    orig_join = threading.Thread.join
    loop_joins: list[str] = []

    def _forbid_loop_join(self, timeout=None):
        loop_joins.append(self.name)
        return orig_join(self, timeout=timeout)

    monkeypatch.setattr(threading.Thread, "join", _forbid_loop_join)
    assert await srv_mod._run_in_fresh_thread(lambda: 99) == 99
    assert loop_joins == [], f"expected zero blocking thread.join calls on event loop, got {loop_joins}"

    # Exception and StopIteration handling remain intact.
    with pytest.raises(ValueError, match="bad"):
        await srv_mod._run_in_fresh_thread(lambda: (_ for _ in ()).throw(ValueError("bad")))
    with pytest.raises(RuntimeError, match="StopIteration"):
        await srv_mod._run_in_fresh_thread(lambda: (_ for _ in ()).throw(StopIteration()))


# ---------------------------------------------------------------------------
# 5. Pre-baked fs_ops & office_worker opt-in, st_uid==0, byte-hash verification & per-sandbox latch
# ---------------------------------------------------------------------------
async def test_prebaked_fs_ops_and_office_worker_fast_path_and_fallback(tmp_path: Path, monkeypatch):
    from sandbox_mcp import office_worker as ow_mod
    from sandbox_mcp.backends import base as base_mod
    from sandbox_mcp.backends.local import LocalBackend

    prebaked = tmp_path / "prebaked"
    pkg_dir = prebaked / "sandbox_mcp"
    pkg_dir.mkdir(parents=True)

    src_pkg = Path(ow_mod.__file__).resolve().parent
    shutil.copy(src_pkg / "backends" / "fs_ops.py", prebaked / "fs_ops.py")
    (pkg_dir / "__init__.py").write_text("", encoding="utf-8")
    for fname in ow_mod._OFFICE_MODULES:
        shutil.copy(src_pkg / fname, pkg_dir / fname)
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
            return await orig_run(handle, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds)

        local.run = recording_run  # type: ignore[method-assign]

        # 1. Opt-in only: when CONCLAVE_SANDBOX_PREBAKED_DIR is unset, prebaked is NEVER attempted (zero wasted execs).
        monkeypatch.delenv("CONCLAVE_SANDBOX_PREBAKED_DIR", raising=False)
        recorded_stdins.clear()
        await local.put_file(h1, "optin.txt", b"opt-in check")
        assert len(recorded_stdins) == 1 and len(recorded_stdins[0]) > 10_000
        assert await local.get_file(h1, "optin.txt") == b"opt-in check"

        # 2. When CONCLAVE_SANDBOX_PREBAKED_DIR points to a non-root-owned dir (st_uid != 0), bootstrap rejects
        #    with exit 77, falls back cleanly to stdin, and latches False ONLY for that sandbox ID!
        monkeypatch.setenv("CONCLAVE_SANDBOX_PREBAKED_DIR", str(prebaked))
        if os.geteuid() != 0:
            recorded_stdins.clear()
            await local.put_file(h1, "nonroot.txt", b"fallback nonroot")
            assert len(recorded_stdins) == 2  # prebaked attempt rejected (exit 77) + stdin fallback
            assert len(recorded_stdins[-1]) > 10_000
            k1 = base_mod._sandbox_latch_key(h1)
            k2 = base_mod._sandbox_latch_key(h2)
            assert local._prebaked_fs_latch[k1] is False
            assert k2 not in local._prebaked_fs_latch  # per-sandbox latch: h2 is unaffected!

            recorded_stdins.clear()
            res_nr = await ow_mod.run_office_in_executor(
                local,
                h1,
                "create",
                params={"format": "xlsx", "title": "NonRoot", "tables": [{"columns": ["A"], "rows": [[1]]}]},
                provenance=ow_mod.DeliverableProvenance(
                    space_id="sp", epoch=1, task_id="t", root_task_id="t", sources=[]
                ),
            )
            assert res_nr["ok"] is True
            assert any("code_b64" in s for s in recorded_stdins)
            assert local._prebaked_office_latch[k1] is False
            assert k2 not in local._prebaked_office_latch

        # 3. With st_uid == 0 (simulated via test-only stat shim in script wrapper), actual module bytes are hashed
        #    and exec'd directly without shipping 31 KB fs_ops or 324 KB office code_b64; tampering 1 byte fails!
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
            return await orig_run(handle, patched, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds)

        local.run = root_sim_run  # type: ignore[method-assign]
        recorded_stdins.clear()
        await local.put_file(h2, "hi.txt", b"hello prebaked")
        assert len(recorded_stdins) == 1 and len(recorded_stdins[0]) < 500
        assert local._prebaked_fs_latch[base_mod._sandbox_latch_key(h2)] is True
        assert await local.get_file(h2, "hi.txt") == b"hello prebaked"

        recorded_stdins.clear()
        res_ok = await ow_mod.run_office_in_executor(
            local,
            h2,
            "create",
            params={"format": "xlsx", "title": "Prebaked", "tables": [{"columns": ["A"], "rows": [[1]]}]},
            provenance=ow_mod.DeliverableProvenance(
                space_id="sp", epoch=1, task_id="t", root_task_id="t", sources=[]
            ),
        )
        assert res_ok["ok"] is True and res_ok["data"][:4] == b"PK\x03\x04"
        assert len(recorded_stdins) == 1 and "code_b64" not in recorded_stdins[0] and len(recorded_stdins[0]) < 2_000
        assert local._prebaked_office_latch[base_mod._sandbox_latch_key(h2)] is True

        # Tampering 1 byte of fs_ops.py or office.py fails actual-bytes SHA-256 verification and falls back!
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
        assert local._prebaked_fs_latch[base_mod._sandbox_latch_key(h2)] is False

        recorded_stdins.clear()
        res_fb = await ow_mod.run_office_in_executor(
            local,
            h2,
            "create",
            params={"format": "xlsx", "title": "Fallback", "tables": [{"columns": ["A"], "rows": [[2]]}]},
            provenance=ow_mod.DeliverableProvenance(
                space_id="sp", epoch=1, task_id="t", root_task_id="t", sources=[]
            ),
        )
        assert res_fb["ok"] is True and any("code_b64" in s for s in recorded_stdins)
        assert local._prebaked_office_latch[base_mod._sandbox_latch_key(h2)] is False
    finally:
        with contextlib.suppress(OSError):
            os.chmod(prebaked, 0o755)
            os.chmod(pkg_dir, 0o755)
        await local.destroy(h1)
        await local.destroy(h2)


# ---------------------------------------------------------------------------
# 6. pptx_render fast bounded preview encoding
# ---------------------------------------------------------------------------
def test_pptx_render_fast_bounded_preview_image():
    from PIL import Image, ImageDraw
    from sandbox_mcp.pptx_render import _MAX_OUTPUT_IMAGE_BYTES, _encode_bounded_preview_image

    # Clean corporate slide -> crisp PNG via fast compress_level=1.
    clean = Image.new("RGB", (1200, 675), (255, 255, 255))
    draw = ImageDraw.Draw(clean)
    draw.rectangle((40, 40, 1160, 120), fill=(30, 63, 158))
    data_c, mime_c, wc, hc = _encode_bounded_preview_image(clean, Image)
    assert mime_c == "image/png" and len(data_c) <= 190_000 and (wc, hc) == (1200, 675)

    # High-entropy noisy slide -> bounded JPEG strictly under _MAX_OUTPUT_IMAGE_BYTES (monotonic downscale!).
    noisy = Image.frombytes("RGB", (1200, 675), os.urandom(1200 * 675 * 3))
    data_n, mime_n, wn, hn = _encode_bounded_preview_image(noisy, Image)
    assert mime_n == "image/jpeg" and len(data_n) <= _MAX_OUTPUT_IMAGE_BYTES and wn > 0 and hn > 0

    huge_noisy = Image.frombytes("RGB", (2400, 1350), os.urandom(2400 * 1350 * 3))
    data_h, mime_h, wh, hh = _encode_bounded_preview_image(huge_noisy, Image)
    assert mime_h == "image/jpeg" and len(data_h) <= _MAX_OUTPUT_IMAGE_BYTES and wh > 0 and hh > 0


# ---------------------------------------------------------------------------
# 7. Store RDS IAM token cache & DB pool toggle
# ---------------------------------------------------------------------------
def test_store_iam_token_cache_and_pool_toggle(monkeypatch):
    import boto3
    from sandbox_mcp import store as store_mod

    store_mod._rds_client.cache_clear()
    with store_mod._IAM_TOKEN_LOCK:
        store_mod._IAM_TOKEN_CACHE.clear()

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
        kw1 = store_mod._iam_kwargs_sync(url)
        kw2 = store_mod._iam_kwargs_sync(url)
        assert kw1 == kw2 == {"password": "tok-1-db.internal", "sslmode": "require"}
        assert rds_clients == 1 and token_calls == 1

        monkeypatch.setenv("CONCLAVE_SANDBOX_DB_POOL", "0")
        assert store_mod._pooling_enabled() is False
        monkeypatch.setenv("CONCLAVE_SANDBOX_DB_POOL", "1")
        assert store_mod._pooling_enabled() is True
    finally:
        store_mod._rds_client.cache_clear()
        with store_mod._IAM_TOKEN_LOCK:
            store_mod._IAM_TOKEN_CACHE.clear()


# ---------------------------------------------------------------------------
# 8. Sessions: single sandbox_scope RPC, 15s health cache + recovery, upkeep dedup, & out() read dedup
# ---------------------------------------------------------------------------
async def test_sessions_scope_dedup_health_cache_recovery_and_upkeep_dedup():
    from sandbox_mcp.config import Limits
    from sandbox_mcp.sessions import SessionManager
    from sandbox_mcp.store import LiveWorker
    from sandbox_mcp.worker import WorkerGone

    scope_calls: list[tuple[str, list[int]]] = []
    alive_calls: list[str] = []
    ping_calls: list[str] = []
    run_calls: list[str] = []

    class FakeCore:
        async def sandbox_scope(self, task_id: str, label_ids: list[int]) -> dict:
            scope_calls.append((task_id, list(label_ids)))
            return {
                "key": "chat:sp1:e1",
                "space_id": "sp1",
                "epoch": 1,
                "thread_root_id": None,
                "root_task_id": task_id,
                "requested_by": "ana",
                "background": False,
                "session_kind": "conversation",
                "owner_task_id": None,
                "running": True,
                "revoked": False,
                "allowed": True,
                "reset_marker": 0,
            }

        async def check_sandbox_scopes(self, refs: list[dict]) -> list[dict]:
            return [{"alive": True, "running": True, "reset_marker": 0} for _ in refs]

        async def record_sandbox_audit(self, **kw) -> None:
            return None

    class FakeBackend:
        name = "kubernetes"

        def __init__(self):
            self.alive_map = {"sbx_1": True, "sbx_2": True}
            self.destroyed: list[str] = []

        def owns(self, handle: dict) -> bool:
            return True

        def handle_for(self, sbid: str) -> dict:
            return {"pod": sbid}

        async def create(self, sbid: str, template: str) -> dict:
            self.alive_map[sbid] = True
            return {"pod": sbid}

        async def write_workspace_mark(self, handle: dict, mark: str) -> None:
            return None

        async def alive(self, handle: dict) -> bool:
            pod = handle["pod"]
            alive_calls.append(pod)
            return self.alive_map.get(pod, False)

        async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
            return self.alive_map.get(handle["pod"], False)

        async def destroy(self, handle: dict) -> None:
            self.destroyed.append(handle["pod"])

        async def stop_processes(self, handle: dict) -> None:
            return None

    class FakeStore:
        def __init__(self):
            self.sess = {
                "session_id": "ses_1",
                "scope_key": "chat:sp1:e1",
                "space_id": "sp1",
                "epoch": 1,
                "thread_root_id": None,
                "root_task_id": "t1",
                "started_by": "ana",
                "background": False,
                "session_kind": "conversation",
                "owner_task_id": None,
                "last_task_id": "t1",
                "last_root_task_id": "t1",
                "template": "python",
                "state": "idle",
                "sandbox_id": "sbx_1",
                "label_ids": [10, 20],
                "reset_marker": 0,
                "notice": "",
                "notice_seq": 0,
                "snapshot_uri": None,
                "snapshot_sha": None,
                "snapshot_files": 0,
                "snapshot_manifest": {},
                "has_jobs": False,
            }
            self.sbs = {
                "sbx_1": {
                    "sandbox_id": "sbx_1",
                    "status": "active",
                    "handle": {"pod": "sbx_1"},
                    "template": "python",
                    "backend": "kubernetes",
                    "unreachable_since": None,
                }
            }
            self.workers = {
                "sbx_1": {
                    "sandbox_id": "sbx_1",
                    "generation": 1,
                    "control_key": "aa" * 32,
                    "workspace_mark": "m1",
                }
            }
            self.next_box = 2
            self.clear_unreachable_calls = 0

        @contextlib.asynccontextmanager
        async def one_connection(self):
            yield

        @contextlib.asynccontextmanager
        async def only_one(self):
            yield True

        async def find(self, scope_key: str):
            return dict(self.sess) if scope_key == self.sess["scope_key"] else None

        async def find_by_last_task(self, task_id: str):
            return dict(self.sess) if task_id == self.sess["last_task_id"] else None

        async def session(self, sid: str):
            return dict(self.sess)

        async def sandbox(self, sbid: str):
            return dict(self.sbs[sbid]) if sbid in self.sbs else None

        async def worker(self, sbid: str):
            return dict(self.workers[sbid]) if sbid in self.workers else None

        async def set_worker(self, sbid: str, gen: int, key: str, *, workspace_mark: str = ""):
            self.workers[sbid] = {"sandbox_id": sbid, "generation": gen, "control_key": key, "workspace_mark": workspace_mark}

        async def clear_unreachable(self, sbid: str):
            self.clear_unreachable_calls += 1

        async def take_with_context(self, sid, kind, task_id, tool, seconds):
            if self.sess["state"] not in ("ready", "busy", "idle"):
                return "moved", None, None, None, None
            sbid = self.sess["sandbox_id"]
            lease = {"lease_id": f"lse_{sbid}", "session_id": sid, "kind": kind}
            return "ok", lease, dict(self.sess), dict(self.sbs[sbid]), dict(self.workers[sbid])

        async def give_back(self, lease):
            return None

        async def begin_start(self, sid, holder, backend, limits, patience):
            sbid = f"sbx_{self.next_box}"
            self.next_box += 1
            box = {"sandbox_id": sbid, "status": "starting", "handle": {}, "template": "python", "backend": backend, "unreachable_since": None}
            self.sbs[sbid] = box
            self.sess.update(state="starting", sandbox_id=sbid)
            return "start", dict(box)

        async def created(self, sbid, handle, *, ready=False):
            self.sbs[sbid]["handle"] = handle
            self.sbs[sbid]["status"] = "ready" if ready else "active"
            return True

        async def started(self, sid, holder):
            self.sess["state"] = "ready"
            return True

        async def lose_sandbox(self, sid, notice, *, sandbox_id=None):
            self.sess.update(state="stopped", sandbox_id=None, notice=notice, notice_seq=self.sess["notice_seq"] + 1)
            return True

        async def stopping(self, sbid):
            return True

        async def released(self, sbid):
            return None

        async def last_session_of(self, sbid):
            return None

        async def event(self, *a, **kw):
            return 1, None

        async def reported(self, *a, **kw):
            return None

        async def unrecorded(self, sid, root):
            return [], [], 0

        async def notice_seen(self, sid, root, seq):
            return None

        async def add_cell(self, *a, **kw):
            return None

        async def drop_dead_leases(self):
            return None

        async def all_live_workers(self):
            sbid = self.sess["sandbox_id"]
            if not sbid:
                return []
            w = self.workers[sbid]
            return [
                LiveWorker(
                    sandbox_id=sbid,
                    status="active",
                    handle=self.sbs[sbid]["handle"],
                    workspace_mark=w["workspace_mark"],
                    generation=w["generation"],
                    control_key=w["control_key"],
                    session_id="ses_1",
                    snapshot_uri=None,
                    snapshot_sha=None,
                    snapshot_files=0,
                    unreachable_since=None,
                )
            ]

        async def stuck_switches(self):
            return []

        async def half_closed(self):
            return []

        async def unreported(self, after=0):
            return []

        async def open_sessions(self):
            return [dict(self.sess)]

        async def running_unleased(self):
            sbid = self.sess["sandbox_id"]
            return [{**self.sess, "handle": self.sbs[sbid]["handle"], "workspace_mark": self.workers[sbid]["workspace_mark"]}]

        async def unused(self, limits):
            return []

        async def expired(self, limits):
            return []

        async def without_session(self):
            return []

        async def surplus_clean(self, limits):
            return []

        async def to_destroy(self, limits):
            return []

        async def claim_gc_blobs(self, grace):
            return []

        async def gc_manifests(self, grace):
            return []

        async def reserve_clean(self, backend, tpl, limits):
            return None

        async def close(self):
            return None

    backend = FakeBackend()
    store = FakeStore()
    mgr = SessionManager(
        FakeCore(),  # type: ignore[arg-type]
        backend,  # type: ignore[arg-type]
        store,  # type: ignore[arg-type]
        object(),  # type: ignore[arg-type]
        limits=Limits(pool_size=0, health_cache_seconds=15.0),
    )

    async def fake_start(handle, key, gen, *, max_quiet=None, ws_mark=""):
        return None

    async def fake_ping(handle, key, gen, *, wait=15):
        ping_calls.append(handle["pod"])
        return {"ok": True, "mark_ok": True}

    async def fake_run(handle, key, gen, cell, code, timeout):
        pod = handle["pod"]
        run_calls.append(pod)
        if not backend.alive_map.get(pod, False):
            raise WorkerGone("pod evicted")
        return {"ok": True, "exit_code": 0, "stdout": f"ran on {pod}", "stderr": "", "result": pod, "names": [], "cells": 1, "seconds": 0.01}

    mgr.worker.start = fake_start  # type: ignore[method-assign]
    mgr.worker.ping = fake_ping  # type: ignore[method-assign]
    mgr.worker.run = fake_run  # type: ignore[method-assign]

    async def fake_save(held_or_sess, **kw):
        from sandbox_mcp.sessions import SaveReport

        return SaveReport(state="saved", manifest_paths=("a.csv",))

    mgr.save_workspace = fake_save  # type: ignore[method-assign]

    call = SimpleNamespace(claims=SimpleNamespace(task_id="t1", root_task="t1", space="sp1", epoch=1))

    # 1. Single sandbox_scope RPC with pre-hinted labels [10, 20]!
    async with mgr.use(call, "python", kind="run") as held1:  # type: ignore[arg-type]
        assert len(scope_calls) == 1 and scope_calls[0] == ("t1", [10, 20])
        assert held1.health_cached is False
        assert alive_calls == ["sbx_1"] and ping_calls == ["sbx_1"]
        # clear_unreachable was skipped because unreachable_since was already None!
        assert store.clear_unreachable_calls == 0

    # 2. Second call within 15s skips BOTH alive() AND worker.ping()!
    alive_calls.clear()
    ping_calls.clear()
    scope_calls.clear()
    async with mgr.use(call, "python", kind="run") as held2:  # type: ignore[arg-type]
        assert len(scope_calls) == 1 and scope_calls[0] == ("t1", [10, 20])
        assert held2.health_cached is True
        assert alive_calls == [] and ping_calls == []
        res = await mgr.run_python(call, held2, "c1", "cell-1", "1+1", 30)  # type: ignore[arg-type]
        assert res["result"] == "sbx_1"

    # 3. Cached sandbox dies right before call 3 -> run_python detects WorkerGone and transparently recreates sbx_2!
    backend.alive_map["sbx_1"] = False
    alive_calls.clear()
    ping_calls.clear()
    run_calls.clear()
    async with mgr.use(call, "python", kind="run") as held3:  # type: ignore[arg-type]
        assert held3.health_cached is True
        res = await mgr.run_python(call, held3, "c2", "cell-2", "2+2", 30)  # type: ignore[arg-type]
        assert res["result"] == "sbx_2"
        assert held3.sandbox_id == "sbx_2"
        assert "sbx_1" in backend.destroyed
        assert run_calls == ["sbx_1", "sbx_2"]

    # 4. upkeep_once probes sbx_2 ONCE (in heartbeat_once), NOT again in running_unleased!
    alive_calls.clear()
    ping_calls.clear()
    up = await mgr.upkeep_once()
    assert up["errors"] == []
    assert alive_calls == ["sbx_2"], f"expected 1 alive check per upkeep tick, got {alive_calls}"
    assert ping_calls == ["sbx_2"], f"expected 1 ping check per upkeep tick, got {ping_calls}"
    assert store.clear_unreachable_calls == 0


async def test_server_out_skips_duplicate_record_reads_and_python_uses_manifest_paths():
    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.sessions import SaveReport, SessionLease

    record_reads_calls: list[list[dict]] = []
    list_files_calls = 0

    class FakeCore:
        async def record_reads(self, task_id: str, server: str, items: list[dict]) -> None:
            record_reads_calls.append(items)

        async def runtime_config(self, max_age: float = 0.0) -> dict:
            return {}

    class FakeBackend:
        async def get_file(self, handle, path, max_bytes=200_000):
            return b"hello world"

        async def list_files(self, handle, path="."):
            nonlocal list_files_calls
            list_files_calls += 1
            return [{"path": "from_exec.txt", "type": "file", "bytes": 10}]

    class FakeStore:
        url = "postgresql://unused"

        async def event(self, *a, **kw):
            return 1, None

        async def reported(self, *a, **kw):
            return None

    mcp_server = srv_mod.create(
        core=FakeCore(),  # type: ignore[arg-type]
        backend=FakeBackend(),  # type: ignore[arg-type]
        store=FakeStore(),  # type: ignore[arg-type]
        artifacts=object(),  # type: ignore[arg-type]
        snapshots=object(),  # type: ignore[arg-type]
    )
    claims = SimpleNamespace(space="sp1", epoch=1, task_id="t1", root_task="t1", sub="ana")
    held = SessionLease(
        session={"session_id": "ses_1", "state": "idle", "label_ids": [10]},
        sandbox={"sandbox_id": "sbx_1", "handle": {}, "template": "python", "backend": "local"},
        scope={},
        lease={"lease_id": "lse_1"},
        synced_labels=frozenset({10}),
    )

    @contextlib.asynccontextmanager
    async def fake_use(*a, **kw):
        yield held

    async def fake_sync(call, h):
        h.synced_labels = frozenset({10})
        return [10]

    async def fake_taint(call, h, extra=None):
        return [10]

    async def fake_inputs(sid):
        return []

    async def fake_run_python(call, h, cell, cell_ref, code, timeout):
        return {
            "exit_code": 0,
            "stdout": "ok",
            "stderr": "",
            "result": "42",
            "timed_out": False,
            "stopped": "",
            "died": "",
            "variables": ["x"],
            "cells": 1,
            "seconds": 0.01,
            "notice": "",
            "save": SaveReport(state="saved", manifest_paths=("data/model.csv", "out/chart.png")),
        }

    mcp_server._sessions.use = fake_use  # type: ignore[method-assign]
    mcp_server._sessions.sync_reads = fake_sync  # type: ignore[method-assign]
    mcp_server._sessions.taint = fake_taint  # type: ignore[method-assign]
    mcp_server._sessions.session_inputs = fake_inputs  # type: ignore[method-assign]
    mcp_server._sessions.run_python = fake_run_python  # type: ignore[method-assign]

    async def fake_check(_tool):
        return SimpleNamespace(claims=claims, permitted=[10])

    tools = {n: mcp_server._tool_manager._tools[n].fn for n in ("read_file", "python")}
    for fn in tools.values():
        for cell in fn.__closure__ or ():
            if cell.cell_contents.__class__.__name__ == "Guard":
                cell.cell_contents.check = fake_check

    # read_file calls out() with default object_ref="derived" and no evidence -> skips duplicate record_reads!
    r_read = await tools["read_file"](path="hello.txt")
    assert not r_read.is_error
    assert record_reads_calls == [], f"expected zero duplicate record_reads for read_file, got {record_reads_calls}"
    assert r_read.meta["conclave"]["label_ids"] == [10]

    # python calls out() WITH cell_ref + evidence -> DOES call record_reads AND skips backend.list_files()!
    r_py = await tools["python"](code="x = 42\nx")
    assert not r_py.is_error
    assert list_files_calls == 0, "expected sandbox.python to derive inputs from manifest_paths without list_files()"
    assert len(record_reads_calls) == 1
    assert record_reads_calls[0][0]["evidence"]["inputs"] == ["data/model.csv", "out/chart.png"]


# ---------------------------------------------------------------------------
# 9. Audit regression tests: ExecHandshakeError, WorkerCut re-run, lease renewer,
#    non-python health probing, pool check+timeout, 0006 indexes, GC isolation, seed cancel
# ---------------------------------------------------------------------------
async def test_k8s_exec_handshake_error_vs_midstream_and_store_pool_config(monkeypatch):
    from importlib import resources

    from kubernetes import stream as kubernetes_stream
    from sandbox_mcp import store as store_mod
    from sandbox_mcp.backends import ExecHandshakeError
    from sandbox_mcp.backends.kubernetes import KubernetesBackend

    kb = KubernetesBackend(namespace="sandboxes", pools={}, api=(None, None))
    monkeypatch.setattr(kb, "_exec_core", lambda: (SimpleNamespace(connect_get_namespaced_pod_exec=None), lambda: None))

    # Pre-WebSocket failure in stream() raises ExecHandshakeError.
    def _fail_handshake(*_a, **_kw):
        raise RuntimeError("pod not found 404")

    monkeypatch.setattr(kubernetes_stream, "stream", _fail_handshake)
    with pytest.raises(ExecHandshakeError):
        await kb.run({"pod": "dead-pod", "namespace": "sandboxes"}, "echo hi", 10)

    # Mid-stream failure AFTER stream() succeeded MUST NOT be wrapped as ExecHandshakeError!
    class _MidStreamFail:
        sock = SimpleNamespace(ping=lambda: None)
        returncode = None

        def is_open(self):
            return True

        def update(self, timeout=0):
            raise OSError("connection reset mid-cell")

        def peek_stdout(self):
            return ""

        def peek_stderr(self):
            return ""

        def close(self):
            pass

    monkeypatch.setattr(kubernetes_stream, "stream", lambda *_a, **_kw: _MidStreamFail())
    with pytest.raises(OSError, match="connection reset mid-cell"):
        await kb.run({"pod": "live-pod", "namespace": "sandboxes"}, "echo hi", 10)

    # store._pool_for passes check=AsyncConnectionPool.check_connection and timeout=5.0.
    captured_pools: list[dict] = []

    class _FakeAsyncPool:
        @staticmethod
        async def check_connection(conn):
            return None

        def __init__(self, conninfo, **kwargs):
            self.closed = False
            captured_pools.append({"conninfo": conninfo, **kwargs})

        async def open(self):
            return None

        async def close(self):
            self.closed = True

    monkeypatch.setattr(store_mod, "AsyncConnectionPool", _FakeAsyncPool)
    monkeypatch.setenv("CONCLAVE_SANDBOX_DB_POOL", "1")
    monkeypatch.delenv("CONCLAVE_STORE_IAM", raising=False)
    try:
        pool = await store_mod._pool_for("postgresql://u@host:5432/sandbox_test_check")
        assert pool is not None
        assert captured_pools[-1]["timeout"] == 5.0
        assert captured_pools[-1]["check"] is _FakeAsyncPool.check_connection
    finally:
        await store_mod.close_pools()

    # 0006_perf_indexes.sql covers find_by_last_task (last_task_id + owner_task_id)!
    mig_sql = resources.files("sandbox_mcp").joinpath("migrations/0006_perf_indexes.sql").read_text()
    assert "sandbox_session_open_last_task" in mig_sql
    assert "sandbox_session_open_owner_task" in mig_sql


async def test_sessions_audit_hardening_non_python_probe_worker_cut_renew_and_gc():
    from sandbox_mcp.backends import ExecHandshakeError
    from sandbox_mcp.config import Limits
    from sandbox_mcp.sessions import SaveReport, SessionLease, SessionManager
    from sandbox_mcp.worker import WorkerCut

    alive_calls: list[str] = []
    after_cut_calls: list[tuple[str, str]] = []
    renew_calls: list[str] = []

    class _Core:
        async def sandbox_scope(self, task_id: str, label_ids: list[int]) -> dict:
            return {
                "key": "chat:sp1:e1",
                "space_id": "sp1",
                "epoch": 1,
                "thread_root_id": None,
                "root_task_id": task_id,
                "requested_by": "ana",
                "background": False,
                "session_kind": "conversation",
                "owner_task_id": None,
                "running": True,
                "revoked": False,
                "allowed": True,
                "reset_marker": 0,
            }

        async def check_sandbox_scopes(self, refs: list[dict]) -> list[dict]:
            return [{"alive": True, "running": True, "reset_marker": 0} for _ in refs]

        async def record_sandbox_audit(self, **kw) -> None:
            return None

    class _Backend:
        name = "kubernetes"

        def __init__(self):
            self.alive_map = {"sbx_1": True, "sbx_2": True, "sbx_3": True}

        def owns(self, handle: dict) -> bool:
            return True

        def handle_for(self, sbid: str) -> dict:
            return {"pod": sbid}

        async def create(self, sbid: str, template: str) -> dict:
            self.alive_map[sbid] = True
            return {"pod": sbid}

        async def write_workspace_mark(self, handle: dict, mark: str) -> None:
            return None

        async def alive(self, handle: dict) -> bool:
            alive_calls.append(handle["pod"])
            return self.alive_map.get(handle["pod"], False)

        async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
            return self.alive_map.get(handle["pod"], False)

        async def destroy(self, handle: dict) -> None:
            return None

        async def stop_processes(self, handle: dict) -> None:
            return None

    class _Store:
        def __init__(self):
            self.sess = {
                "session_id": "ses_1",
                "scope_key": "chat:sp1:e1",
                "space_id": "sp1",
                "epoch": 1,
                "thread_root_id": None,
                "root_task_id": "t1",
                "started_by": "ana",
                "background": False,
                "session_kind": "conversation",
                "owner_task_id": None,
                "last_task_id": "t1",
                "last_root_task_id": "t1",
                "template": "python",
                "state": "idle",
                "sandbox_id": "sbx_1",
                "label_ids": [1],
                "reset_marker": 0,
                "notice": "",
                "notice_seq": 0,
                "snapshot_uri": None,
                "snapshot_sha": None,
                "snapshot_files": 0,
                "snapshot_manifest": {},
                "has_jobs": False,
            }
            self.sbs = {
                "sbx_1": {"sandbox_id": "sbx_1", "status": "active", "handle": {"pod": "sbx_1"}, "template": "python", "backend": "kubernetes", "unreachable_since": None},
            }
            self.workers = {
                "sbx_1": {"sandbox_id": "sbx_1", "generation": 1, "control_key": "aa" * 32, "workspace_mark": "m1"},
            }
            self.next_box = 2
            self.valid_leases = {"lse_sbx_1"}

        @contextlib.asynccontextmanager
        async def one_connection(self):
            yield

        @contextlib.asynccontextmanager
        async def only_one(self):
            yield True

        async def find(self, scope_key: str):
            return dict(self.sess) if scope_key == self.sess["scope_key"] else None

        async def find_by_last_task(self, task_id: str):
            return dict(self.sess)

        async def session(self, sid: str):
            return dict(self.sess)

        async def sandbox(self, sbid: str):
            return dict(self.sbs[sbid]) if sbid in self.sbs else None

        async def worker(self, sbid: str):
            return dict(self.workers[sbid]) if sbid in self.workers else None

        async def set_worker(self, sbid: str, gen: int, key: str, *, workspace_mark: str = ""):
            self.workers[sbid] = {"sandbox_id": sbid, "generation": gen, "control_key": key, "workspace_mark": workspace_mark}

        async def renew(self, lease_id: str, seconds: float) -> bool:
            renew_calls.append(lease_id)
            return lease_id in self.valid_leases

        async def take_with_context(self, sid, kind, task_id, tool, seconds):
            if self.sess["state"] not in ("ready", "busy", "idle"):
                return "moved", None, None, None, None
            sbid = self.sess["sandbox_id"]
            lid = f"lse_{sbid}"
            self.valid_leases.add(lid)
            return "ok", {"lease_id": lid, "session_id": sid, "kind": kind}, dict(self.sess), dict(self.sbs[sbid]), dict(self.workers[sbid])

        async def give_back(self, lease):
            return None

        async def begin_start(self, sid, holder, backend, limits, patience):
            sbid = f"sbx_{self.next_box}"
            self.next_box += 1
            box = {"sandbox_id": sbid, "status": "starting", "handle": {}, "template": "python", "backend": backend, "unreachable_since": None}
            self.sbs[sbid] = box
            self.sess.update(state="starting", sandbox_id=sbid)
            return "start", dict(box)

        async def created(self, sbid, handle, *, ready=False):
            self.sbs[sbid]["handle"] = handle
            self.sbs[sbid]["status"] = "ready" if ready else "active"
            return True

        async def started(self, sid, holder):
            self.sess["state"] = "ready"
            return True

        async def lose_sandbox(self, sid, notice, *, sandbox_id=None):
            if sandbox_id:
                self.valid_leases.discard(f"lse_{sandbox_id}")
            self.sess.update(state="stopped", sandbox_id=None, notice=notice, notice_seq=self.sess["notice_seq"] + 1)
            return True

        async def stopping(self, sbid):
            return True

        async def released(self, sbid):
            return None

        async def last_session_of(self, sbid):
            return None

        async def event(self, *a, **kw):
            return 1, None

        async def reported(self, *a, **kw):
            return None

        async def unrecorded(self, sid, root):
            return [], [], 0

        async def notice_seen(self, sid, root, seq):
            return None

        async def add_cell(self, *a, **kw):
            return None

        async def drop_dead_leases(self):
            return None

        async def all_live_workers(self):
            return []

        async def stuck_switches(self):
            return []

        async def half_closed(self):
            return []

        async def unreported(self, after=0):
            return []

        async def open_sessions(self):
            return []

        async def running_unleased(self):
            return []

        async def unused(self, limits):
            return []

        async def expired(self, limits):
            return []

        async def without_session(self):
            return []

        async def surplus_clean(self, limits):
            return []

        async def to_destroy(self, limits):
            return []

        async def claim_gc_blobs(self, grace):
            raise RuntimeError("corrupt URI in gc_blobs")

        async def gc_manifests(self, grace):
            return []

        async def reserve_clean(self, backend, tpl, limits):
            return None

    backend = _Backend()
    store = _Store()
    mgr = SessionManager(
        _Core(),  # type: ignore[arg-type]
        backend,  # type: ignore[arg-type]
        store,  # type: ignore[arg-type]
        object(),  # type: ignore[arg-type]
        limits=Limits(pool_size=0, health_cache_seconds=15.0, lease_seconds=3.0),
    )

    async def fake_start(*a, **kw):
        return None

    async def fake_ping(*a, **kw):
        return {"ok": True, "mark_ok": True}

    async def fake_save(*a, **kw):
        return SaveReport(state="saved")

    mgr.worker.start = fake_start  # type: ignore[method-assign]
    mgr.worker.ping = fake_ping  # type: ignore[method-assign]
    mgr.save_workspace = fake_save  # type: ignore[method-assign]
    call = SimpleNamespace(claims=SimpleNamespace(task_id="t1", root_task="t1", space="sp1", epoch=1))

    # 1. Non-python tools (`kind="use"`, e.g. read_file) NEVER skip remote health probing and recover cleanly!
    mgr._note_healthy("sbx_1")
    backend.alive_map["sbx_1"] = False
    alive_calls.clear()
    async with mgr.use(call, "read_file") as held_rf:  # type: ignore[arg-type]
        assert held_rf.health_cached is False
        assert held_rf.sandbox_id == "sbx_2"
        assert "sbx_1" in alive_calls

    # 2. Mid-stream OSError on a health_cached run_python MUST NOT auto-recover or re-run the cell!
    mgr._note_healthy("sbx_2")
    run_attempts: list[str] = []

    async def _midstream_oserror(handle, key, gen, cell, code, timeout):
        run_attempts.append(handle["pod"])
        raise OSError("mid-stream socket drop")

    mgr.worker.run = _midstream_oserror  # type: ignore[method-assign]
    async with mgr.use(call, "python", kind="run") as held_os:  # type: ignore[arg-type]
        assert held_os.health_cached is True
        with pytest.raises(OSError, match="mid-stream socket drop"):
            await mgr.run_python(call, held_os, "c_os", "cell-os", "x=1", 30)  # type: ignore[arg-type]
    assert run_attempts == ["sbx_2"]

    # 3. Pre-handoff ExecHandshakeError recovers to sbx_3, AND WorkerCut during re-run routes through _after_cut!
    mgr._note_healthy("sbx_2")
    backend.alive_map["sbx_2"] = False
    run_attempts.clear()

    async def _handshake_then_cut(handle, key, gen, cell, code, timeout):
        pod = handle["pod"]
        run_attempts.append(pod)
        if pod == "sbx_2":
            raise ExecHandshakeError("pod evicted before websocket upgrade")
        raise WorkerCut("run")

    async def _fake_after_cut(handle, w, cell):
        after_cut_calls.append((handle["pod"], cell))
        return {"ok": True, "exit_code": 0, "stdout": "recovered via after_cut", "stderr": "", "result": "ok", "names": [], "cells": 1, "seconds": 0.01}

    mgr.worker.run = _handshake_then_cut  # type: ignore[method-assign]
    mgr._after_cut = _fake_after_cut  # type: ignore[method-assign]
    async with mgr.use(call, "python", kind="run") as held_cut:  # type: ignore[arg-type]
        assert held_cut.health_cached is True
        res_cut = await mgr.run_python(call, held_cut, "c_cut", "cell-cut", "x=2", 30)  # type: ignore[arg-type]
        assert res_cut["stdout"] == "recovered via after_cut"
        assert held_cut.sandbox_id == "sbx_3"
    assert run_attempts == ["sbx_2", "sbx_3"]
    assert after_cut_calls == [("sbx_3", "c_cut")]

    # 4. _renew_loop keeps renewing the replacement lease after held.lease swaps during cached recovery!
    held_ren = SessionLease(
        session=dict(store.sess),
        sandbox={"sandbox_id": "sbx_old", "handle": {"pod": "sbx_old"}},
        scope={},
        lease={"lease_id": "lse_old"},
        worker={"control_key": "aa" * 32, "generation": 1},
    )
    store.valid_leases = {"lse_new"}
    renew_calls.clear()

    async def _swap_on_old_renew(lease_id: str, seconds: float) -> bool:
        renew_calls.append(lease_id)
        if lease_id == "lse_old":
            held_ren.lease = {"lease_id": "lse_new"}
            held_ren.sandbox = {"sandbox_id": "sbx_3", "handle": {"pod": "sbx_3"}}
            return False
        return True

    store.renew = _swap_on_old_renew  # type: ignore[method-assign]
    orig_sleep = asyncio.sleep
    mgr.limits = Limits(pool_size=0, lease_seconds=3.0, supervisor_quiet_seconds=10.0)
    # Drive _renew_loop directly with fast monkeypatched sleep to deterministically assert lse_old -> lse_new!
    renew_calls.clear()
    held_ren.lease = {"lease_id": "lse_old"}
    held_ren.sandbox = {"sandbox_id": "sbx_old", "handle": {"pod": "sbx_old"}}
    ticks = 0

    async def _fast_sleep(_delay: float) -> None:
        nonlocal ticks
        ticks += 1
        if ticks > 4:
            raise asyncio.CancelledError
        await orig_sleep(0)

    orig_sessions_sleep = asyncio.sleep
    asyncio.sleep = _fast_sleep  # type: ignore[assignment]
    try:
        with pytest.raises(asyncio.CancelledError):
            await mgr._renew_loop(held_ren)
    finally:
        asyncio.sleep = orig_sessions_sleep  # type: ignore[assignment]
    assert "lse_old" in renew_calls and "lse_new" in renew_calls

    # 5. GC Step 9 exception is caught in summary["errors"] and does NOT stall Step 10 warm-pool refill!
    refill_called = False

    async def _track_refill():
        nonlocal refill_called
        refill_called = True
        return [], []

    mgr._refill_warm_pool = _track_refill  # type: ignore[method-assign]
    up = await mgr.upkeep_once()
    assert refill_called is True
    assert any("gc_blobs:" in e for e in up["errors"])


async def test_seed_copy_cancels_sibling_tasks_before_releasing_parent_hold():
    from sandbox_mcp.config import Limits
    from sandbox_mcp.sessions import SessionLease, SessionManager
    from sandbox_mcp.snapshots import SnapshotMissing

    hold_released = False
    sibling_cancelled = False
    sibling_started = asyncio.Event()

    class _Core:
        async def check_sandbox_scopes(self, refs):
            return [{"alive": True, "running": True, "reset_marker": 0}]

        async def sandbox_scope(self, task_id, label_ids):
            return {"allowed": True}

    class _Store:
        async def save_info(self, sid):
            return SimpleNamespace(
                save_seq=1,
                snapshot_manifest={
                    "a.txt": {"sha256": "a" * 64, "bytes": 10, "mtime_ns": 1, "uri": "file:///snaps/a"},
                    "b.txt": {"sha256": "b" * 64, "bytes": 10, "mtime_ns": 1, "uri": "file:///snaps/b"},
                },
            )

        async def session(self, sid):
            return {"session_id": sid, "state": "idle", "space_id": "sp1", "epoch": 1, "label_ids": [1], "reset_marker": 0}

        async def copy_inputs(self, src, dst):
            return None

        async def register_blobs(self, sid, blobs):
            return None

    class _Snaps:
        def blob_place(self, space, epoch, sid, sha, *, nonce=None):
            return f"file:///snaps/{sid}/{sha}-{nonce}"

        async def copy(self, src, dst, space, sha, expected_bytes=None):
            nonlocal sibling_cancelled
            if sha.startswith("a"):
                await sibling_started.wait()
                raise SnapshotMissing(src)
            sibling_started.set()
            try:
                await asyncio.sleep(10.0)
            except asyncio.CancelledError:
                assert hold_released is False, "sibling copy must be cancelled BEFORE parent hold releases!"
                sibling_cancelled = True
                raise
            return 10

    mgr = SessionManager(_Core(), object(), _Store(), _Snaps(), limits=Limits(pool_size=0))  # type: ignore[arg-type]

    @contextlib.asynccontextmanager
    async def _fake_hold(*_a, **_kw):
        nonlocal hold_released
        try:
            yield object()
        finally:
            hold_released = True

    async def _fake_taint(*_a, **_kw):
        return [1]

    mgr._hold_saved = _fake_hold  # type: ignore[method-assign]
    mgr.taint = _fake_taint  # type: ignore[method-assign]

    call = SimpleNamespace(claims=SimpleNamespace(task_id="t2", root_task="t1", space="sp1", epoch=1))
    held = SessionLease(
        session={"session_id": "ses_child", "space_id": "sp1", "epoch": 1, "state": "idle", "label_ids": []},
        sandbox={"sandbox_id": "sbx_c", "handle": {}},
        scope={},
        lease={"lease_id": "lse_c"},
    )
    parent = {
        "session_id": "ses_parent",
        "space_id": "sp1",
        "epoch": 1,
        "reset_marker": 0,
        "session_kind": "conversation",
        "root_task_id": "t1",
    }
    with pytest.raises(FileNotFoundError, match="a.txt is no longer in storage"):
        await mgr._copy_saved(call, held, parent, ["a.txt", "b.txt"], "seed_from_parent", "your lead")  # type: ignore[arg-type]
    assert sibling_cancelled is True
    assert hold_released is True


async def test_512mi_memory_bound_defaults_and_asset_prefetch_budget(monkeypatch):
    import importlib.util
    import sys

    from sandbox_mcp import office_worker as ow_mod
    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.sessions import SessionLease

    monkeypatch.delenv("CONCLAVE_OFFICE_MAX_CONCURRENT", raising=False)
    monkeypatch.delenv("CONCLAVE_OFFICE_MAX_CONCURRENT_WORKERS", raising=False)
    monkeypatch.delenv("CONCLAVE_EXPORT_AUDIT_CONCURRENCY", raising=False)
    # A second copy, read as it is at start-up. Reloading the real one would leave the server catching an error class that
    # is no longer the one raised, for every test after this.
    spec = importlib.util.spec_from_file_location("sandbox_mcp.office_worker_fresh", ow_mod.__file__)
    fresh = importlib.util.module_from_spec(spec)
    monkeypatch.setitem(sys.modules, spec.name, fresh)
    spec.loader.exec_module(fresh)
    assert fresh.MAX_CONCURRENT_WORKERS == 2

    # Pre-fetch aggregate budget check rejects oversized artifact sets BEFORE downloading ANY blob bytes!
    get_calls: list[str] = []

    class _FakeCore:
        async def artifact(self, aid: str, task_id: str = ""):
            return {
                "artifact_id": aid,
                "space_id": "sp1",
                "epoch": 1,
                "name": f"{aid}.png",
                "uri": f"file:///tmp/{aid}.png",
                "label_ids": [1],
                "size_bytes": 4_000_000,
            }

        async def record_reads(self, *_a, **_kw):
            return None

    class _FakeArtifacts:
        base = "file:///tmp"

        async def get(self, uri: str) -> bytes:
            get_calls.append(uri)
            return b"x" * 10

    class _FakeStore:
        url = "postgresql://unused"

    mcp_server = srv_mod.create(
        core=_FakeCore(),  # type: ignore[arg-type]
        backend=SimpleNamespace(name="kubernetes"),  # type: ignore[arg-type]
        store=_FakeStore(),  # type: ignore[arg-type]
        artifacts=_FakeArtifacts(),  # type: ignore[arg-type]
        snapshots=object(),  # type: ignore[arg-type]
    )
    oc_fn = mcp_server._tool_manager._tools["office_create"].fn
    resolve_fn = None
    audit_sem = None
    for cell in oc_fn.__closure__ or ():
        val = cell.cell_contents
        if callable(val) and getattr(val, "__name__", "") == "_resolve_pptx_brand_assets":
            resolve_fn = val
    for cell in mcp_server._tool_manager._tools["export"].fn.__closure__ or ():
        val = cell.cell_contents
        if isinstance(val, asyncio.Semaphore):
            audit_sem = val
    assert audit_sem is not None and audit_sem._value == 1
    assert resolve_fn is not None

    call = SimpleNamespace(
        claims=SimpleNamespace(space="sp1", epoch=1, task_id="t1", root_task="t1"),
        permitted=[1],
    )
    held = SessionLease(
        session={"session_id": "ses_1", "state": "idle", "label_ids": [1]},
        sandbox={"sandbox_id": "sbx_1", "handle": {}},
        scope={},
        lease={"lease_id": "lse_1"},
    )
    # 3 distinct 4 MB artifacts = 12 MB > MAX_PPTX_AUX_ASSETS_BYTES (9.5 MB) -> rejected with ZERO downloads!
    with pytest.raises(ValueError, match="maximum aggregate size"):
        await resolve_fn(
            call,
            held,
            template_path=None,
            template_artifact_id=None,
            brand=None,
            sections=[
                {"title": "S1", "image": {"artifact_id": "art_1"}},
                {"title": "S2", "image": {"artifact_id": "art_2"}},
                {"title": "S3", "image": {"artifact_id": "art_3"}},
            ],
        )
    assert get_calls == [], f"expected zero blob downloads when aggregate declared size exceeds budget, got {get_calls}"


@pytest.mark.asyncio
async def test_recover_dead_cached_sandbox_refuses_session_reset_and_cleans_up_lease_on_notice_error():
    """H-A + LOW 1: recovery must fail closed if session_id changed (Reset/Release) and never leak new_lease."""
    from types import SimpleNamespace

    from sandbox_mcp.sessions import SessionLease, SessionManager

    given_back: list[dict] = []

    class _FakeStore:
        async def session(self, sid):
            return {"session_id": sid, "state": "closed", "label_ids": [7]}

        async def lose_sandbox(self, *_a, **_kw):
            return True

        async def give_back(self, lease):
            given_back.append(lease)

    class _FakeBackend:
        async def destroy(self, _h):
            return None

    mgr = SessionManager(object(), _FakeBackend(), _FakeStore(), object())  # type: ignore[arg-type]

    # H-A: _acquire_lease returns a brand-new session_id (e.g. concurrent Reset closed ses_old)
    async def _acquire_new_session(*_a, **_kw):
        return (
            {"session_id": "ses_brand_new", "state": "ready", "label_ids": []},
            {"sandbox_id": "sbx_new", "handle": {}},
            {"lease_id": "lse_new"},
            {"control_key": "00" * 32, "generation": 1},
            False,
        )

    mgr._acquire_lease = _acquire_new_session  # type: ignore[method-assign]
    call = SimpleNamespace(claims=SimpleNamespace(root_task="t1"))
    held = SessionLease(
        session={"session_id": "ses_old", "state": "idle", "label_ids": [7]},
        sandbox={"sandbox_id": "sbx_old", "handle": {}, "template": "python"},
        scope={"key": "k"},
        lease={"lease_id": "lse_old"},
    )
    with pytest.raises(RuntimeError, match="reset"):
        await mgr._recover_dead_cached_sandbox(call, held, [])
    assert given_back == [{"lease_id": "lse_new"}], "new lease must be given back when session was reset"
    assert held.session_id == "ses_old"

    # LOW 1: if _take_notice fails on same session, new_lease is still given back cleanly
    given_back.clear()

    async def _acquire_same_session(*_a, **_kw):
        return (
            {"session_id": "ses_old", "state": "ready", "label_ids": [7]},
            {"sandbox_id": "sbx_new2", "handle": {}},
            {"lease_id": "lse_new2"},
            {"control_key": "00" * 32, "generation": 1},
            False,
        )

    async def _boom_notice(*_a, **_kw):
        raise RuntimeError("db blip")

    mgr._acquire_lease = _acquire_same_session  # type: ignore[method-assign]
    mgr._take_notice = _boom_notice  # type: ignore[method-assign]
    with pytest.raises(RuntimeError, match="db blip"):
        await mgr._recover_dead_cached_sandbox(call, held, [])
    assert given_back == [{"lease_id": "lse_new2"}], "new lease must not leak when _take_notice fails"


def test_zip_entry_data_slice_rejects_name_mismatch_encrypted_patched_and_corrupt_deflate():
    """M-A + LOW 5: zip_entry_data_slice enforces local/central filename match, refuses flags 0/5/6, and wraps zlib.error."""
    import io
    import struct
    import zipfile

    from sandbox_mcp import office

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/media/a.bin", b"hello world " * 20)
    base = bytearray(buf.getvalue())

    # 1. Local/central filename mismatch (e.g. local says xl/vbaProj.bin, CD says xl/media/a.bin)
    mismatched = bytearray(base)
    idx = mismatched.index(b"xl/media/a.bin")
    mismatched[idx : idx + len(b"xl/media/a.bin")] = b"xl/vbaProj.bin"
    with pytest.raises(ValueError, match="filename mismatch"):
        office._read_zip_parts(bytes(mismatched))

    # 2. Encrypted / patched flag bits (0x01, 0x20, 0x40) rejected
    for flag in (0x01, 0x20, 0x40):
        flagged = bytearray(base)
        old_f = struct.unpack_from("<H", flagged, 6)[0]
        struct.pack_into("<H", flagged, 6, old_f | flag)
        with pytest.raises(ValueError, match="unsupported or encrypted"):
            office._read_zip_parts(bytes(flagged))

    # 3. LOW 5: corrupt deflate stream raises ValueError, not raw zlib.error
    corrupt = bytearray(base)
    with zipfile.ZipFile(io.BytesIO(bytes(corrupt)), "r") as zf:
        info = zf.infolist()[0]
        fn_len, ex_len = struct.unpack_from("<HH", corrupt, info.header_offset + 26)
        payload_start = info.header_offset + 30 + fn_len + ex_len
    corrupt[payload_start : payload_start + 4] = b"\xff\xff\xff\xff"
    with pytest.raises(ValueError, match="corrupt ZIP deflate"):
        office._read_zip_parts(bytes(corrupt))


@pytest.mark.asyncio
async def test_after_cut_keeps_polling_on_exec_handshake_error():
    """M-C: _after_cut treats ExecHandshakeError like WorkerUnreachable and keeps polling instead of hiding execution."""
    from sandbox_mcp.backends.base import ExecHandshakeError
    from sandbox_mcp.sessions import SessionManager

    attempts = 0

    class _FakeWorker:
        async def last(self, _h, _k, _g):
            nonlocal attempts
            attempts += 1
            if attempts == 1:
                raise ExecHandshakeError("transient 503 handshake")
            return {"last_cell": "cell_1", "reply": {"ok": True, "stdout": "done"}}

    mgr = SessionManager(object(), object(), object(), object())  # type: ignore[arg-type]
    mgr.worker = _FakeWorker()  # type: ignore[assignment]
    res = await mgr._after_cut({}, {"control_key": "00" * 32, "generation": 1}, "cell_1")
    assert attempts == 2
    assert isinstance(res, dict) and res["stdout"] == "done"


def test_scan_zip_xml_detects_utf32_secret_in_zip_extra_field():
    """LOW 4: UTF-32-LE secret hidden in a ZIP entry extra field is detected on both preloaded and raw paths."""
    import io
    import zipfile

    from sandbox_mcp import office, server

    secret = "AKIAIOSFODNN7EXAMPLE"
    utf32_extra = b"\xef\xbe" + len(secret.encode("utf-32-le")).to_bytes(2, "little") + secret.encode("utf-32-le")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zi = zipfile.ZipInfo("doc.txt")
        zi.extra = utf32_extra
        zf.writestr(zi, b"benign text")
    raw_zip = buf.getvalue()

    assert server._scan_zip_xml(raw_zip) is not None
    parts, infos, comment = office._read_zip_parts_with_meta(raw_zip)
    assert server._scan_zip_xml(raw_zip, preloaded_parts=parts, preloaded_infos=infos, preloaded_comment=comment) is not None


@pytest.mark.asyncio
async def test_docker_backend_does_not_misclassify_user_stderr_as_handshake_error(monkeypatch):
    """LOW 8: user command printing 'no such container' while container is running must not raise ExecHandshakeError."""
    from sandbox_mcp.backends.base import ExecHandshakeError, ExecResult
    from sandbox_mcp.backends.docker import DockerBackend

    db = DockerBackend()

    async def _fake_docker(*args, **_kw):
        if args[0] == "exec":
            return ExecResult(1, "", "No such container: spoofed")
        if args[0] == "inspect":
            return ExecResult(0, "true\n", "")
        return ExecResult(0, "", "")

    monkeypatch.setattr(db, "_docker", _fake_docker)
    res = await db.run({"container": "cid_live"}, "echo 'No such container' >&2; exit 1", timeout=5)
    assert res.exit_code == 1

    # When inspect confirms the container is NOT running, ExecHandshakeError IS raised
    async def _fake_docker_dead(*args, **_kw):
        if args[0] == "exec":
            return ExecResult(1, "", "Error response from daemon: Container cid_dead is not running")
        if args[0] == "inspect":
            return ExecResult(0, "false\n", "")
        return ExecResult(0, "", "")

    monkeypatch.setattr(db, "_docker", _fake_docker_dead)
    with pytest.raises(ExecHandshakeError):
        await db.run({"container": "cid_dead"}, "true", timeout=5)


@pytest.mark.asyncio
async def test_sandbox_iam_connection_evicts_cached_token_and_retries(monkeypatch):
    """LOW 9: _IamAsyncConnection evicts a stale cached IAM token on OperationalError and retries once."""
    import psycopg
    from sandbox_mcp import store

    monkeypatch.setenv("CONCLAVE_STORE_IAM", "1")
    url = "postgresql://sbx@db.example:5432/conclave_sandbox"
    store._evict_iam_token(url)
    minted = iter(["tok_stale", "tok_fresh"])

    class _FakeRds:
        def generate_db_auth_token(self, *_a):
            return next(minted)

    monkeypatch.setattr(store, "_rds_client", lambda _r: _FakeRds())
    seen_passwords: list[str] = []

    async def _fake_super_connect(cls, conninfo="", **kwargs):
        seen_passwords.append(kwargs["password"])
        if len(seen_passwords) == 1:
            raise psycopg.OperationalError("password auth failed")
        return "ok_conn"

    monkeypatch.setattr(psycopg.AsyncConnection, "connect", classmethod(_fake_super_connect))
    conn = await store._IamAsyncConnection.connect(url)
    assert conn == "ok_conn"
    assert seen_passwords == ["tok_stale", "tok_fresh"]
    store._evict_iam_token(url)


def test_bomless_utf32_secret_blocked_across_all_dlp_paths():
    """Pass 3 L-2: BOM-less UTF-32 credential is blocked on plain ZIP, _scan_export_normalized, and EOCD-suffixed entries."""
    import io
    import zipfile

    from sandbox_mcp import office, server

    secret_utf32 = b"x" + "AKIAIOSFODNN7EXAMPLE".encode("utf-32-le")

    # 1. Top-level _scan_export_normalized
    assert server._scan_export_normalized(secret_utf32) is not None

    # 2. Plain _scan_zip_xml entry loop AND preloaded path even when entry tail contains PK\x05\x06
    payload_with_eocd = secret_utf32 + b"PK\x05\x06"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("notes.bin", payload_with_eocd)
    raw_zip = buf.getvalue()

    assert server._scan_zip_xml(raw_zip) is not None
    parts, infos, comment = office._read_zip_parts_with_meta(raw_zip)
    assert server._scan_zip_xml(raw_zip, preloaded_parts=parts, preloaded_infos=infos, preloaded_comment=comment) is not None


@pytest.mark.asyncio
async def test_healthy_exec_handshake_error_hides_internal_details_and_maps_to_session_busy():
    """Pass 3 L-1: transient ExecHandshakeError on a healthy sandbox never leaks pod/IP details and raises SessionBusy."""
    from types import SimpleNamespace

    from sandbox_mcp.backends.base import ExecHandshakeError
    from sandbox_mcp.sessions import SessionBusy, SessionLease, SessionManager

    class _FakeWorker:
        async def run(self, *_a, **_kw):
            raise ExecHandshakeError("sandbox exec handshake failed")

    mgr = SessionManager(object(), object(), object(), object())  # type: ignore[arg-type]
    mgr.worker = _FakeWorker()  # type: ignore[assignment]

    async def _probe_healthy(*_a, **_kw):
        return "healthy", ""

    async def _fake_periodic(_held, coro, **_kw):
        return await coro, None

    mgr._probe_alive_and_mark = _probe_healthy  # type: ignore[method-assign]
    mgr.run_with_periodic_save = _fake_periodic  # type: ignore[method-assign]

    call = SimpleNamespace(claims=SimpleNamespace(root_task="t1"))
    held = SessionLease(
        session={"session_id": "ses_1", "state": "ready", "label_ids": []},
        sandbox={"sandbox_id": "sbx_1", "handle": {"pod": "sandbox-secret-pod-10-0-41-17"}},
        scope={},
        lease={"lease_id": "lse_1"},
        worker={"control_key": "00" * 32, "generation": 1, "workspace_mark": "m1"},
    )
    with pytest.raises(SessionBusy) as exc_info:
        await mgr.run_python(call, held, "c1", "ref1", "1+1", 30)
    assert "sandbox-secret-pod" not in str(exc_info.value)
    assert "10.0.41.17" not in str(exc_info.value)
