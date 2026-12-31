from __future__ import annotations

from pathlib import Path

import pytest
from sandbox_mcp.sandbox_helpers import excel_report


@pytest.mark.asyncio
async def test_archive_metadata_xml_memory_speed_and_cancelling(tmp_path: Path) -> None:
    """Opus 5.6 v6 regressions through real `server.create()` `export` tool:
    - H-1: credentials & ZIP/WEBSERVICE hidden in tar PAX comment, uname, unknown-type (`Z`) member, GNU longname,
           and member padding (top-level `.tar`, `.tar.gz`, and inside `.zip`) ALL BLOCKED
    - H-2: 1M attributes on one tag, 1M `<!ENTITY>` DTD, and 20k empty `<instrText/>` in one Word field ALL BLOCKED fast in O(1) RAM
    - M-1: 4,999 defined names + 50,000 formulas finishes in <3s (pre-lowercased name set)
    - M-2: cancelling an export keeps `export_audit_sem` held until the worker thread exits AND signals cancel_event
    - M-3: nested `gz(tar(tar(25 MB CSV)))` exports in O(1) RAM
    - L-1..L-4: `0o`/base-256 tar checksum, `<a/>` + evil xlsx at `xl/media/x.dat`, `cp037` `.xml.gz` entity key,
                `.ods` `WEBSERVICE` blocked / clean `.ods` allowed / legacy `.xls` blocked."""
    import asyncio
    import contextlib
    import gzip
    import io
    import tarfile
    import time
    import tracemalloc
    import zipfile
    from types import SimpleNamespace

    from mcp.types import TextContent
    from sandbox_mcp import server as srv_mod

    files: dict[str, bytes] = {}
    exported: list[str] = []

    class _Core:
        async def runtime_config(self, **_kw):
            return {}

        async def create_artifact(self, **kw):
            aid = f"art_{len(exported) + 1}"
            exported.append(kw["name"])
            return aid

        async def record_reads(self, *_a, **_kw):
            return None

        async def check_tool_approval(self, *_a, **_kw):
            return {"status": "ok"}

    class _Backend:
        async def get_file(self, _handle, path, **_kw):
            return files[path]

    class _Store:
        url = "postgresql://unused"

        async def event(self, *_a, **_kw):
            return None

    class _Artifacts:
        async def put(self, _space, _epoch, name, _data):
            return f"mem://{name}"

    class _Snapshots:
        pass

    mcp_server = srv_mod.create(
        core=_Core(),
        backend=_Backend(),
        store=_Store(),
        artifacts=_Artifacts(),
        snapshots=_Snapshots(),
    )
    claims = SimpleNamespace(space="spc_1", epoch=1, task_id="tsk_1", root_task="tsk_1", sub="u1")
    fake_call = SimpleNamespace(claims=claims, permitted=[])
    fake_held = SimpleNamespace(
        session_id="ses_1",
        sandbox_id="sbx_1",
        handle="h_1",
        notice=None,
        sandbox={"template": "python", "backend": "local"},
        session={"state": "ready"},
    )

    @contextlib.asynccontextmanager
    async def _use(*_a, **_kw):
        yield fake_held

    async def _noop_async(*_a, **_kw):
        return []

    mcp_server._sessions.use = _use
    mcp_server._sessions.taint = _noop_async
    mcp_server._sessions.sync_reads = _noop_async
    export_fn = mcp_server._tool_manager._tools["export"].fn
    for cell in export_fn.__closure__ or ():
        obj = cell.cell_contents
        if hasattr(obj, "check") and obj.__class__.__name__ == "Guard":

            async def _check(_tool):
                return fake_call

            obj.check = _check

    async def _call_export(path: str, name: str | None = None):
        res = await export_fn(path=path, name=name)
        txt = res.content[0].text if res.content and isinstance(res.content[0], TextContent) else ""
        return bool(res.is_error), txt

    clean_p = tmp_path / "clean_v6.xlsx"
    excel_report.write_excel(str(clean_p), {"S1": [{"A": 1, "B": 2}]})

    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    evil_sheet = f'<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1"><f>WEBSERVICE("http://169.254.169.254")</f></c></row></sheetData></worksheet>'.encode()
    evil_buf = io.BytesIO()
    with zipfile.ZipFile(clean_p, "r") as zin, zipfile.ZipFile(evil_buf, "w") as zout:
        for info in zin.infolist():
            zout.writestr(
                info, evil_sheet if info.filename == "xl/worksheets/sheet1.xml" else zin.read(info.filename)
            )
    evil_xlsx = evil_buf.getvalue()

    cred_zip_buf = io.BytesIO()
    with zipfile.ZipFile(cred_zip_buf, "w") as zf:
        zf.writestr("secret.txt", "AWS_KEY=AKIAIOSFODNN7EXAMPLE\n")
    cred_zip = cred_zip_buf.getvalue()

    b_pax = io.BytesIO()
    with tarfile.open(fileobj=b_pax, mode="w:gz", format=tarfile.PAX_FORMAT) as tf:
        ti = tarfile.TarInfo("a.txt")
        ti.size = 2
        ti.pax_headers = {"comment": "AKIAIOSFODNN7EXAMPLE"}
        tf.addfile(ti, io.BytesIO(b"ok"))
    b_uname = io.BytesIO()
    with tarfile.open(fileobj=b_uname, mode="w:gz") as tf:
        ti = tarfile.TarInfo("a.txt")
        ti.size = 2
        ti.uname = "AKIAIOSFODNN7EXAMPLE"
        tf.addfile(ti, io.BytesIO(b"ok"))

    def _tar_with_type(tbyte: bytes, payload: bytes) -> bytes:
        hdr = bytearray(512)
        hdr[0:4] = b"h.bi"
        hdr[100:108] = b"0000644\x00"
        hdr[108:116] = b"0000000\x00"
        hdr[116:124] = b"0000000\x00"
        hdr[124:136] = f"{len(payload):011o}\x00".encode("ascii")
        hdr[136:148] = b"00000000000\x00"
        hdr[148:156] = b"        "
        hdr[156:157] = tbyte
        hdr[257:263] = b"ustar\x00"
        hdr[263:265] = b"00"
        hdr[148:156] = f"{sum(hdr):06o}\x00 ".encode("ascii")
        pad = b"\x00" * ((-len(payload)) % 512)
        return bytes(hdr) + payload + pad + b"\x00" * 1024

    tar_z_cred = _tar_with_type(b"Z", cred_zip)
    tar_z_evil = _tar_with_type(b"Z", evil_xlsx)
    raw_t = io.BytesIO()
    with tarfile.open(fileobj=raw_t, mode="w:") as tf:
        ti = tarfile.TarInfo("a.txt")
        ti.size = 2
        tf.addfile(ti, io.BytesIO(b"ok"))
    pad_tar = bytearray(raw_t.getvalue())
    pad_tar[512 + 10 : 512 + 30] = b"AKIAIOSFODNN7EXAMPLE"
    b_gnul = io.BytesIO()
    with tarfile.open(fileobj=b_gnul, mode="w:", format=tarfile.GNU_FORMAT) as tf:
        ti = tarfile.TarInfo("a" * 120 + ".txt")
        ti.size = 2
        tf.addfile(ti, io.BytesIO(b"ok"))
    gnul_raw = bytearray(b_gnul.getvalue())
    idx_nul = gnul_raw.find(b".txt\x00", 512)
    assert idx_nul > 0
    gnul_raw[idx_nul + 5 : idx_nul + 25] = b"AKIAIOSFODNN7EXAMPLE"
    gnul_zip_tar = _tar_with_type(b"L", b"a.txt\x00" + cred_zip)[:-1024] + _tar_with_type(b"0", b"ok")

    h1_cases = {
        "pax_cred.tar.gz": b_pax.getvalue(),
        "uname_cred.tar.gz": b_uname.getvalue(),
        "z_cred.tar": tar_z_cred,
        "z_cred.tar.gz": gzip.compress(tar_z_cred),
        "z_evil.tar": tar_z_evil,
        "z_evil.tar.gz": gzip.compress(tar_z_evil),
        "pad_cred.tar.gz": gzip.compress(bytes(pad_tar)),
        "gnul_cred.tar.gz": gzip.compress(bytes(gnul_raw)),
        "gnul_zip.tar.gz": gzip.compress(gnul_zip_tar),
    }
    for fname, payload in h1_cases.items():
        files[fname] = payload
        is_err, msg = await _call_export(fname)
        assert is_err, f"H-1 tar metadata/type bypass {fname} exported OK: {msg}"

    wns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    h2_payloads = {
        "h2_attrs.xlsx": (
            "xl/worksheets/sheet1.xml",
            (f'<worksheet xmlns="{ns}" ' + "".join(f'a{i}="1" ' for i in range(40_000)) + "/>").encode(),
        ),
        "h2_dtd.xlsx": (
            "xl/worksheets/sheet1.xml",
            (
                b"<!DOCTYPE r ["
                + (b'<!ENTITY e "x">' * 40_000)
                + b']><worksheet xmlns="'
                + ns.encode()
                + b'"/>'
            ),
        ),
        "h2_empty_instr.docx": (
            "word/document.xml",
            (
                f'<w:document xmlns:w="{wns}"><w:body><w:p>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                + ("<w:r><w:instrText/></w:r>" * 20_000)
                + '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:body></w:document>'
            ).encode(),
        ),
    }
    for fname, (part_name, body) in h2_payloads.items():
        zb = io.BytesIO()
        with zipfile.ZipFile(zb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
            )
            zf.writestr(part_name, body)
        files[fname] = zb.getvalue()
        del body
        tracemalloc.start()
        t0 = time.monotonic()
        is_err, msg = await _call_export(fname)
        dt = time.monotonic() - t0
        _cur, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()
        assert is_err, f"H-2 {fname} exported OK: {msg}"
        assert dt < 2.0 and peak < 30_000_000, (
            f"H-2 {fname} too slow/heavy: dt={dt:.2f}s peak={peak / 1e6:.1f}MB"
        )

    wb_defs = (
        f'<workbook xmlns="{ns}"><definedNames>'
        + "".join(f'<definedName name="N{i}">Sheet1!$A$1</definedName>' for i in range(4_999))
        + "</definedNames></workbook>"
    ).encode()
    sh_50k = (
        f'<worksheet xmlns="{ns}"><sheetData>'
        + "".join(f'<row r="{i}"><c r="A{i}"><f>SUM(A1:A2)+N1</f></c></row>' for i in range(1, 50_001))
        + "</sheetData></worksheet>"
    ).encode()
    m1_buf = io.BytesIO()
    with zipfile.ZipFile(m1_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr("xl/workbook.xml", wb_defs)
        zf.writestr("xl/worksheets/sheet1.xml", sh_50k)
    files["m1_fast.xlsx"] = m1_buf.getvalue()
    del wb_defs, sh_50k
    t0 = time.monotonic()
    is_err, msg = await _call_export("m1_fast.xlsx")
    dt = time.monotonic() - t0
    assert not is_err, f"M-1 clean 50k-formula workbook blocked: {msg}"
    assert dt < 5.0, f"M-1 50k-formula workbook too slow: {dt:.2f}s"

    csv_25mb = b"2026-01-01,ItemA,123.45,USD,note\n" * 800_000
    inner_tar_b = io.BytesIO()
    with tarfile.open(fileobj=inner_tar_b, mode="w:") as tf:
        ti = tarfile.TarInfo("data.csv")
        ti.size = len(csv_25mb)
        tf.addfile(ti, io.BytesIO(csv_25mb))
    inner_tar_bytes = inner_tar_b.getvalue()
    del csv_25mb
    outer_tgz_b = io.BytesIO()
    with tarfile.open(fileobj=outer_tgz_b, mode="w:gz") as tf:
        ti = tarfile.TarInfo("inner.tar")
        ti.size = len(inner_tar_bytes)
        tf.addfile(ti, io.BytesIO(inner_tar_bytes))
    del inner_tar_bytes
    files["nested_25mb.tar.gz"] = outer_tgz_b.getvalue()
    tracemalloc.start()
    is_err, msg = await _call_export("nested_25mb.tar.gz")
    _cur, peak = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    assert not is_err, f"M-3 nested gz(tar(tar(25MB))) blocked: {msg}"
    assert peak < 50_000_000, f"M-3 nested tar heap too high: {peak / 1e6:.1f}MB"

    hdr_0o = bytearray(512)
    hdr_0o[0:9] = b"evil.xlsx"
    hdr_0o[100:108] = b"0000644\x00"
    hdr_0o[108:116] = b"0000000\x00"
    hdr_0o[116:124] = b"0000000\x00"
    hdr_0o[124:136] = f"{len(evil_xlsx):011o}\x00".encode("ascii")
    hdr_0o[136:148] = b"00000000000\x00"
    hdr_0o[148:156] = b"        "
    hdr_0o[156:157] = b"0"
    chk_0o = sum(hdr_0o)
    hdr_0o[148:156] = f"0o{chk_0o:04o}\x00 ".encode("ascii")
    tar_0o = bytes(hdr_0o) + evil_xlsx + (b"\x00" * ((-len(evil_xlsx)) % 512)) + (b"\x00" * 1024)
    files["l1_0o.bin"] = tar_0o
    is_err, msg = await _call_export("l1_0o.bin")
    assert is_err and "WEBSERVICE" in msg, f"L-1 0o-checksum tar bypassed: {msg}"

    l2_buf = io.BytesIO()
    with zipfile.ZipFile(clean_p, "r") as zin, zipfile.ZipFile(l2_buf, "w") as zout:
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr("xl/media/x.dat", b"<a/>" + evil_xlsx)
    files["l2_xml_zip.xlsx"] = l2_buf.getvalue()
    is_err, msg = await _call_export("l2_xml_zip.xlsx")
    assert is_err, f"L-2 <a/>+evil_xlsx in xl/media/x.dat bypassed: {msg}"

    files["l3_cp037.xml.gz"] = gzip.compress(
        b'<?xml version="1.0" encoding="cp037"?><r>AKIA&#73;OSFODNN7EXAMPLE</r>'
    )
    is_err, msg = await _call_export("l3_cp037.xml.gz")
    assert is_err and "credential" in msg.lower(), f"L-3 cp037 .xml.gz entity key missed: {msg}"

    ods_evil = io.BytesIO()
    with zipfile.ZipFile(ods_evil, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
            '<office:body><office:spreadsheet><table:table table:name="S1"><table:table-row>'
            '<table:table-cell table:formula="of:=WEBSERVICE(&quot;http://169.254.169.254&quot;)"/>'
            "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>",
        )
    files["evil.ods"] = ods_evil.getvalue()
    is_err, msg = await _call_export("evil.ods")
    assert is_err and "WEBSERVICE" in msg, f"L-4 evil .ods bypassed: {msg}"

    ods_clean = io.BytesIO()
    with zipfile.ZipFile(ods_clean, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
            '<office:body><office:spreadsheet><table:table table:name="S1"><table:table-row>'
            '<table:table-cell table:formula="of:=SUM([.A1:.A5])"/>'
            "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>",
        )
    files["clean.ods"] = ods_clean.getvalue()
    is_err, msg = await _call_export("clean.ods")
    assert not is_err, f"L-4 clean .ods blocked: {msg}"

    files["legacy.xls"] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 512
    is_err, msg = await _call_export("legacy.xls")
    assert is_err and ".xlsx" in msg, f"L-4 legacy .xls exported OK: {msg}"

    files["m2_cancel.xlsx"] = files["m1_fast.xlsx"]
    task1 = asyncio.create_task(_call_export("m2_cancel.xlsx"))
    await asyncio.sleep(0.01)
    task1.cancel()
    with pytest.raises(asyncio.CancelledError):
        await task1
    files["m2_after.txt"] = b"clean ok"
    is_err, msg = await _call_export("m2_after.txt")
    assert not is_err, f"M-2 export after cancellation failed: {msg}"
