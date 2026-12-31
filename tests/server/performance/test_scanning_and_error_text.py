from __future__ import annotations


import pytest


def test_zip_entry_data_slice_rejects_name_mismatch_encrypted_patched_and_corrupt_deflate():
    """M-A + LOW 5: zip_entry_data_slice enforces local/central filename match, refuses flags 0/5/6, and wraps zlib.error."""
    import io
    import struct
    import zipfile

    from sandbox_mcp.office.zip_files import parts as office_parts

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/media/a.bin", b"hello world " * 20)
    base = bytearray(buf.getvalue())

    mismatched = bytearray(base)
    idx = mismatched.index(b"xl/media/a.bin")
    mismatched[idx : idx + len(b"xl/media/a.bin")] = b"xl/vbaProj.bin"
    with pytest.raises(ValueError, match="filename mismatch"):
        office_parts._read_zip_parts(bytes(mismatched))

    for flag in (0x01, 0x20, 0x40):
        flagged = bytearray(base)
        old_f = struct.unpack_from("<H", flagged, 6)[0]
        struct.pack_into("<H", flagged, 6, old_f | flag)
        with pytest.raises(ValueError, match="unsupported or encrypted"):
            office_parts._read_zip_parts(bytes(flagged))

    corrupt = bytearray(base)
    with zipfile.ZipFile(io.BytesIO(bytes(corrupt)), "r") as zf:
        info = zf.infolist()[0]
        fn_len, ex_len = struct.unpack_from("<HH", corrupt, info.header_offset + 26)
        payload_start = info.header_offset + 30 + fn_len + ex_len
    corrupt[payload_start : payload_start + 4] = b"\xff\xff\xff\xff"
    with pytest.raises(ValueError, match="corrupt ZIP deflate"):
        office_parts._read_zip_parts(bytes(corrupt))


@pytest.mark.asyncio
async def test_after_cut_keeps_polling_on_exec_handshake_error():
    """M-C: _after_cut treats ExecHandshakeError like WorkerUnreachable and keeps polling instead of hiding execution."""
    from sandbox_mcp.backends.base.paths import ExecHandshakeError
    from sandbox_mcp.sessions.manager import SessionManager

    attempts = 0

    class _FakeWorker:
        async def last(self, _h, _k, _g):
            nonlocal attempts
            attempts += 1
            if attempts == 1:
                raise ExecHandshakeError("transient 503 handshake")
            return {"last_cell": "cell_1", "reply": {"ok": True, "stdout": "done"}}

    mgr = SessionManager(object(), object(), object(), object())
    mgr.worker = _FakeWorker()
    res = await mgr._after_cut({}, {"control_key": "00" * 32, "generation": 1}, "cell_1")
    assert attempts == 2
    assert isinstance(res, dict) and res["stdout"] == "done"


def test_scan_zip_xml_detects_utf32_secret_in_zip_extra_field():
    """LOW 4: UTF-32-LE secret hidden in a ZIP entry extra field is detected on both preloaded and raw paths."""
    import io
    import zipfile

    from sandbox_mcp.export_checks import zip_scan
    from sandbox_mcp.office.zip_files import parts as office_parts

    secret = "AKIAIOSFODNN7EXAMPLE"
    utf32_extra = (
        b"\xef\xbe" + len(secret.encode("utf-32-le")).to_bytes(2, "little") + secret.encode("utf-32-le")
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zi = zipfile.ZipInfo("doc.txt")
        zi.extra = utf32_extra
        zf.writestr(zi, b"benign text")
    raw_zip = buf.getvalue()

    assert zip_scan._scan_zip_xml(raw_zip) is not None
    parts, infos, comment = office_parts._read_zip_parts_with_meta(raw_zip)
    assert (
        zip_scan._scan_zip_xml(
            raw_zip, preloaded_parts=parts, preloaded_infos=infos, preloaded_comment=comment
        )
        is not None
    )


@pytest.mark.asyncio
async def test_docker_backend_does_not_misclassify_user_stderr_as_handshake_error(monkeypatch):
    """LOW 8: user command printing 'no such container' while container is running must not raise ExecHandshakeError."""
    from sandbox_mcp.backends.base.paths import ExecHandshakeError
    from sandbox_mcp.backends.base.results import ExecResult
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
    from sandbox_mcp.store import connections

    monkeypatch.setenv("CONCLAVE_STORE_IAM", "1")
    url = "postgresql://sbx@db.example:5432/conclave_sandbox"
    connections._evict_iam_token(url)
    minted = iter(["tok_stale", "tok_fresh"])

    class _FakeRds:
        def generate_db_auth_token(self, *_a):
            return next(minted)

    monkeypatch.setattr(connections, "_rds_client", lambda _r: _FakeRds())
    seen_passwords: list[str] = []

    async def _fake_super_connect(cls, conninfo="", **kwargs):
        seen_passwords.append(kwargs["password"])
        if len(seen_passwords) == 1:
            raise psycopg.OperationalError("password auth failed")
        return "ok_conn"

    monkeypatch.setattr(psycopg.AsyncConnection, "connect", classmethod(_fake_super_connect))
    conn = await connections._IamAsyncConnection.connect(url)
    assert conn == "ok_conn"
    assert seen_passwords == ["tok_stale", "tok_fresh"]
    connections._evict_iam_token(url)


def test_bomless_utf32_secret_blocked_across_all_dlp_paths():
    """Pass 3 L-2: BOM-less UTF-32 credential is blocked on plain ZIP, _scan_export_normalized, and EOCD-suffixed entries."""
    import io
    import zipfile

    from sandbox_mcp.export_checks import xml_text, zip_scan
    from sandbox_mcp.office.zip_files import parts as office_parts

    secret_utf32 = b"x" + "AKIAIOSFODNN7EXAMPLE".encode("utf-32-le")

    assert xml_text._scan_export_normalized(secret_utf32) is not None

    payload_with_eocd = secret_utf32 + b"PK\x05\x06"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("notes.bin", payload_with_eocd)
    raw_zip = buf.getvalue()

    assert zip_scan._scan_zip_xml(raw_zip) is not None
    parts, infos, comment = office_parts._read_zip_parts_with_meta(raw_zip)
    assert (
        zip_scan._scan_zip_xml(
            raw_zip, preloaded_parts=parts, preloaded_infos=infos, preloaded_comment=comment
        )
        is not None
    )


@pytest.mark.asyncio
async def test_healthy_exec_handshake_error_hides_internal_details_and_maps_to_session_busy():
    """Pass 3 L-1: transient ExecHandshakeError on a healthy sandbox never leaks pod/IP details and raises SessionBusy."""
    from types import SimpleNamespace

    from sandbox_mcp.backends.base.paths import ExecHandshakeError
    from sandbox_mcp.sessions.errors import SessionBusy
    from sandbox_mcp.sessions.manager import SessionManager
    from sandbox_mcp.sessions.models import SessionLease

    class _FakeWorker:
        async def run(self, *_a, **_kw):
            raise ExecHandshakeError("sandbox exec handshake failed")

    mgr = SessionManager(object(), object(), object(), object())
    mgr.worker = _FakeWorker()

    async def _probe_healthy(*_a, **_kw):
        return "healthy", ""

    async def _fake_periodic(_held, coro, **_kw):
        return await coro, None

    mgr._probe_alive_and_mark = _probe_healthy
    mgr.run_with_periodic_save = _fake_periodic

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
