"""Targeted pure unit tests for root-cause performance optimizations (zero Postgres required)."""

from __future__ import annotations

import hashlib
import io
import zipfile

import pytest


async def test_s3_singleton_client_batch_delete_and_same_bucket_copy(monkeypatch):
    import boto3
    from sandbox_mcp.snapshots import digests
    from sandbox_mcp.snapshots.digests import SnapshotMissing
    from sandbox_mcp.snapshots.store import SnapshotStore

    digests._s3_client.cache_clear()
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
                err.response = {"Error": {"Code": "NoSuchKey"}}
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

        sha = hashlib.sha256(b"hello").hexdigest()
        u1 = store.blob_place("sp_1", 1, "ses_1", sha, nonce="000000000001")
        u2 = store.blob_place("sp_1", 1, "ses_2", sha, nonce="000000000002")
        assert await store.exists(u1) is True
        await store.retire(u1)
        assert len(created_clients) == 1
        assert created_clients[0]["config"].max_pool_connections == 64

        uris = [f"{store.base}/sp_1/e1/ses_1/blobs/{sha}-{i:012x}" for i in range(2350)]
        fail_uri = uris[1500]
        fail_key = fail_uri.removeprefix("s3://my-bucket/")
        fake_client.fail_keys.add(fail_key)

        deleted, failed = await store.delete_many([*uris, "s3://evil-bucket/outside/blob"])
        assert len(fake_client.delete_batches) == 3
        assert sorted(len(b[1]) for b in fake_client.delete_batches) == [350, 1000, 1000]
        assert len(deleted) == 2349
        assert fail_uri not in deleted
        assert len(failed) == 2
        assert {u for u, _ in failed} == {fail_uri, "s3://evil-bucket/outside/blob"}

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

        fake_client.head_response = {"ContentLength": 999, "ChecksumSHA256": sha_b64}
        total_fb1 = await store.copy(u1, u2, "sp_1", sha, expected_bytes=5)
        assert total_fb1 == 5 and len(fake_client.get_calls) == 1 and len(fake_client.upload_calls) == 1

        bad_b64 = base64.b64encode(b"\x00" * 32).decode("ascii")
        fake_client.head_response = {"ContentLength": 5, "ChecksumSHA256": bad_b64}
        total_fb2 = await store.copy(u1, u2, "sp_1", sha, expected_bytes=5)
        assert total_fb2 == 5 and len(fake_client.get_calls) == 2 and len(fake_client.upload_calls) == 2

        fake_client.missing_copy_keys.add(u1.removeprefix("s3://my-bucket/"))
        with pytest.raises(SnapshotMissing):
            await store.copy(u1, u2, "sp_1", sha, expected_bytes=5)
    finally:
        digests._s3_client.cache_clear()


def test_single_pass_office_verify_and_dlp_opens_zip_once(monkeypatch):
    from sandbox_mcp.export_checks import file_kinds
    from sandbox_mcp.office.provenance import DeliverableProvenance
    from sandbox_mcp.office.xlsx.creating import create_xlsx
    from sandbox_mcp.office.zip_files import checking
    from sandbox_mcp.tools import worker_results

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

    monkeypatch.setattr(checking.zipfile, "ZipFile", CountingZipFile)
    monkeypatch.setattr(file_kinds.zipfile, "ZipFile", CountingZipFile)

    blocked = worker_results._verify_and_scan_office_output(
        out_bytes,
        original_bytes=None,
        fmt="xlsx",
        expected_provenance=prov,
        extra_regex="",
    )
    assert blocked is None
    assert open_count == 1, f"expected single ZipFile open for verify + DLP, got {open_count}"

    open_count = 0
    blocked_custom = worker_results._verify_and_scan_office_output(
        out_bytes,
        original_bytes=None,
        fmt="xlsx",
        expected_provenance=prov,
        extra_regex="Single Pass Test",
    )
    assert blocked_custom is not None and "blocked export policy" in blocked_custom
    assert open_count == 1

    buf = io.BytesIO()
    with (
        orig_zipfile(io.BytesIO(out_bytes), "r") as zin,
        orig_zipfile(buf, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            raw = zin.read(info.filename)
            if info.filename == "xl/sharedStrings.xml":
                raw = raw.replace(b"Revenue", b"AKIAIOSFODNN7EXAMPLE")
            zout.writestr(info, raw)
    open_count = 0
    blocked_cred = worker_results._verify_and_scan_office_output(
        buf.getvalue(),
        original_bytes=None,
        fmt="xlsx",
        expected_provenance=prov,
        extra_regex="",
    )
    assert blocked_cred is not None and "credential" in blocked_cred.lower()
    assert open_count == 1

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
                b"PK\x03\x04",
                20,
                0,
                8,
                0,
                0,
                declared_crc,
                len(cdata),
                declared_size,
                len(fn_b),
                0,
            )
            out_buf.write(lfh + fn_b + cdata)
            cdh = struct.pack(
                "<4sHHHHHHIIIHHHHHII",
                b"PK\x01\x02",
                20,
                20,
                0,
                8,
                0,
                0,
                declared_crc,
                len(cdata),
                declared_size,
                len(fn_b),
                0,
                0,
                0,
                0,
                0,
                offset,
            )
            cd_records.append(cdh + fn_b)
        cd_offset = out_buf.tell()
        cd_blob = b"".join(cd_records)
        out_buf.write(cd_blob)
        eocd = struct.pack(
            "<4sHHHHIIH",
            b"PK\x05\x06",
            0,
            0,
            len(entries),
            len(entries),
            len(cd_blob),
            cd_offset,
            0,
        )
        out_buf.write(eocd)
        return out_buf.getvalue()

    forged_bytes = _forge_truncated_file_size(
        out_bytes, "xl/sharedStrings.xml", b"<!-- AKIAIOSFODNN7EXAMPLE -->"
    )
    open_count = 0
    with pytest.raises(ValueError, match="declared file_size does not match decompressed stream"):
        worker_results._verify_and_scan_office_output(
            forged_bytes, original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
        )
    assert open_count == 1

    utf32_secret = codecs.BOM_UTF32_LE + "AKIAIOSFODNN7EXAMPLE".encode("utf-32-le")

    buf_ic = io.BytesIO()
    with (
        orig_zipfile(io.BytesIO(out_bytes), "r") as zin,
        orig_zipfile(buf_ic, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for i, info in enumerate(zin.infolist()):
            raw = zin.read(info.filename)
            new_info = zipfile.ZipInfo(info.filename)
            new_info.compress_type = zipfile.ZIP_DEFLATED
            if i == 0:
                new_info.comment = utf32_secret
            zout.writestr(new_info, raw)
    open_count = 0
    blocked_ic = worker_results._verify_and_scan_office_output(
        buf_ic.getvalue(), original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
    )
    assert blocked_ic is not None and "credential" in blocked_ic.lower()
    assert open_count == 1

    buf_ac = io.BytesIO()
    with (
        orig_zipfile(io.BytesIO(out_bytes), "r") as zin,
        orig_zipfile(buf_ac, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            zout.writestr(info.filename, zin.read(info.filename))
        zout.comment = utf32_secret
    open_count = 0
    blocked_ac = worker_results._verify_and_scan_office_output(
        buf_ac.getvalue(), original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
    )
    assert blocked_ac is not None and "credential" in blocked_ac.lower()
    assert open_count == 1

    inner_buf = io.BytesIO()
    with orig_zipfile(inner_buf, "w", zipfile.ZIP_DEFLATED) as inner_z:
        inner_z.writestr("secret.txt", b"AKIAIOSFODNN7EXAMPLE")
    poly_entry = b"JUNK_PREFIX_BYTES" + inner_buf.getvalue() + b"TRAILING_NON_NUL_BYTES"

    buf_nested = io.BytesIO()
    with (
        orig_zipfile(io.BytesIO(out_bytes), "r") as zin,
        orig_zipfile(buf_nested, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            zout.writestr(info.filename, zin.read(info.filename))
        stored_info = zipfile.ZipInfo("xl/media/blob.png")
        stored_info.compress_type = zipfile.ZIP_STORED
        zout.writestr(stored_info, poly_entry)
    open_count = 0
    blocked_nested = worker_results._verify_and_scan_office_output(
        buf_nested.getvalue(), original_bytes=None, fmt="xlsx", expected_provenance=prov, extra_regex=""
    )
    assert blocked_nested is not None and "export refused" in blocked_nested.lower()
    assert open_count <= 2
