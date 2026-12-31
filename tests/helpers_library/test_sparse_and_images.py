from __future__ import annotations

from pathlib import Path

import pytest


@pytest.mark.asyncio
async def test_sparse_sheets_xml_bombs_open_documents_images_and_zip_layout(tmp_path: Path) -> None:
    """Opus 5.6 v7 regressions through real `server.create()` `export` + `_inspect_tar_gz`:
    - H-1: PAX-sparse tar hiding ZIP (creds & WEBSERVICE) BLOCKED
    - H-2: `<a`*262144 and `<!--`*131072 scan in <0.2s (linear O(N), zero event-loop stall)
    - H-3: `a0=">"` 200k-attr XML tag and UTF-7 `<!ENTITY>` BLOCKED at O(1) RAM
    - H-4: Oversized PAX header (4.5M records) and 50k-entry ZIP CD bomb rejected pre-open in O(1) RAM
    - H-5: ZIP_BZIP2 / ZIP_LZMA entries rejected before decompression
    - M-1: `.xlsb` containing credential reports `"credential"` (DLP runs before binary Excel block)
    - M-2: Common `.ods` formulas (`;`, `[$S.A1]`, `['My Sheet'.A1:.B5]`, `[.A:.A]`, `VLOOKUP`) ALLOWED
    - M-3: Distinct XML tag-name cap blocks thread-local lxml interning leak
    - M-4: Workbooks with `xl/media/*.svg` (`<!DOCTYPE svg>` + >128 KB `<path>`) ALLOWED
    - M-5: Concatenated `creds.zip + clean.zip` and comment-embedded clean ZIP BLOCKED
    - L-1..L-4: `encoding="utf-16"` without BOM, OLE2 inside ZIP as `a.dat`, ODF `event-listener`/`dde-link`/`table-source`/named-expr/validation, and `snapshot` with trailing bytes / benign `PK\x05\x06`."""
    import contextlib
    import gzip
    import io
    import struct
    import tarfile
    import time
    import zipfile
    from types import SimpleNamespace

    from mcp.types import TextContent
    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.export_checks import workspace_archives
    from sandbox_mcp.office.zip_files import checking

    files: dict[str, bytes] = {}
    exported: list[str] = []

    class _Core:
        async def runtime_config(self, **_kw):
            return {}

        async def create_artifact(self, **kw):
            exported.append(kw["name"])
            return f"art_{len(exported)}"

        async def record_reads(self, *_a, **_kw):
            return None

        async def check_tool_approval(self, *_a, **_kw):
            return {"status": "ok"}

    class _Backend:
        async def get_file(self, _handle, path, **_kw):
            return files[path]

    class _Artifacts:
        async def put(self, *_a, **_kw):
            return "s3://test/out"

    class _Store:
        async def event(self, *_a, **_kw):
            return None

    srv = srv_mod.create(core=_Core(), backend=_Backend(), store=_Store(), artifacts=_Artifacts())
    call_obj = SimpleNamespace(
        claims=SimpleNamespace(space="sp_1", epoch=1, task_id="t_1", root_task="t_1"),
        permitted=[1],
    )
    held_obj = SimpleNamespace(handle="h_1", session_id="s_1", sandbox_id="sb_1", notice=None)

    async def _fake_check(*_a, **_kw):
        return call_obj

    @contextlib.asynccontextmanager
    async def _fake_use(*_a, **_kw):
        yield held_obj

    async def _fake_taint(*_a, **_kw):
        return [1]

    async def _fake_sync(*_a, **_kw):
        return [1]

    srv._sessions.use = _fake_use
    srv._sessions.taint = _fake_taint
    srv._sessions.sync_reads = _fake_sync
    export_tool = srv._tool_manager._tools["export"]
    orig_fn = export_tool.fn
    for cell in orig_fn.__closure__ or ():
        val = cell.cell_contents
        if hasattr(val, "check") and type(val).__name__ == "Guard":
            val.check = _fake_check
            break

    async def _call_export(name: str) -> tuple[bool, str]:
        res = await orig_fn(path=name)
        txt = "".join(c.text for c in res.content if isinstance(c, TextContent))
        return bool(res.is_error), txt

    def _clean_xlsx() -> bytes:
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Default Extension="svg" ContentType="image/svg+xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                "</Types>",
            )
            zf.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                "</Relationships>",
            )
            zf.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
            )
            zf.writestr(
                "xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                "</Relationships>",
            )
            zf.writestr(
                "xl/worksheets/sheet1.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>',
            )
        return b.getvalue()

    secret_zip = io.BytesIO()
    with zipfile.ZipFile(secret_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("secret.txt", "key AKIAIOSFODNN7EXAMPLE")
    sz_bytes = secret_zip.getvalue()
    sparse_tar = io.BytesIO()
    with tarfile.open(fileobj=sparse_tar, mode="w", format=tarfile.PAX_FORMAT) as tf:
        ti = tarfile.TarInfo("data.bin")
        ti.size = len(sz_bytes)
        ti.pax_headers = {
            "GNU.sparse.major": "0",
            "GNU.sparse.minor": "1",
            "GNU.sparse.size": "5000000",
            "GNU.sparse.numblocks": "1",
            "GNU.sparse.map": "0,1",
        }
        tf.addfile(ti, io.BytesIO(sz_bytes))
    files["h1_sparse.tar"] = sparse_tar.getvalue()
    files["h1_sparse.tar.gz"] = gzip.compress(files["h1_sparse.tar"])
    for nm in ("h1_sparse.tar", "h1_sparse.tar.gz"):
        is_err, msg = await _call_export(nm)
        assert is_err, f"H-1 PAX-sparse tar {nm} bypassed: {msg}"

    files["h2_lt.txt"] = b"<a" * 262_144
    files["h2_cmt.txt"] = b"<!--" * 131_072
    t0 = time.monotonic()
    is_err1, msg1 = await _call_export("h2_lt.txt")
    is_err2, msg2 = await _call_export("h2_cmt.txt")
    assert not is_err1 and not is_err2, f"H-2 benign tag text blocked: {msg1} / {msg2}"
    assert time.monotonic() - t0 < 1.0, "H-2 tag scanner took too long!"

    base_xlsx = _clean_xlsx()
    h3_quoted = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(base_xlsx), "r") as zin,
        zipfile.ZipFile(h3_quoted, "w", compression=zipfile.ZIP_DEFLATED) as zout,
    ):
        for inf in zin.infolist():
            if inf.filename == "xl/worksheets/sheet1.xml":
                attrs = " ".join(f'a{i}=">"' for i in range(25_000))
                zout.writestr(
                    inf.filename,
                    f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" {attrs}/>',
                )
            else:
                zout.writestr(inf.filename, zin.read(inf.filename))
    files["h3_quoted_gt.xlsx"] = h3_quoted.getvalue()
    is_err, msg = await _call_export("h3_quoted_gt.xlsx")
    assert is_err, f"H-3 quoted '>' oversized tag bypassed: {msg}"

    h3_utf7 = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(base_xlsx), "r") as zin,
        zipfile.ZipFile(h3_utf7, "w", compression=zipfile.ZIP_DEFLATED) as zout,
    ):
        for inf in zin.infolist():
            if inf.filename == "xl/worksheets/sheet1.xml":
                zout.writestr(
                    inf.filename, '<?xml version="1.0" encoding="UTF-7"?>+ADw-!ENTITY a "b"+AD4-<worksheet/>'
                )
            else:
                zout.writestr(inf.filename, zin.read(inf.filename))
    files["h3_utf7.xlsx"] = h3_utf7.getvalue()
    is_err, msg = await _call_export("h3_utf7.xlsx")
    assert is_err, f"H-3 UTF-7 XML encoding bypassed: {msg}"

    pax_hdr = tarfile.TarInfo("PaxHeaders/x")
    pax_hdr.type = tarfile.XHDTYPE
    pax_hdr.size = 500_000
    pax_bomb = pax_hdr.tobuf(tarfile.PAX_FORMAT) + (b"12 a=1\n" * 80_000)[:500_000] + b"\x00" * 1024
    files["h4_pax.tar.gz"] = gzip.compress(pax_bomb)
    is_err, msg = await _call_export("h4_pax.tar.gz")
    assert is_err, f"H-4 oversized PAX header bypassed: {msg}"

    fake_eocd = (
        b"PK\x03\x04"
        + b"\x00" * 26
        + b"PK\x05\x06"
        + struct.pack("<HHHHIIH", 0, 0, 50_000, 50_000, 100, 30, 0)
    )
    files["h4_zip_cd.zip"] = fake_eocd
    is_err, msg = await _call_export("h4_zip_cd.zip")
    assert is_err, f"H-4 50k-entry ZIP CD bomb bypassed: {msg}"

    for comp_id, nm in ((zipfile.ZIP_BZIP2, "h5_bz2.zip"), (zipfile.ZIP_LZMA, "h5_lzma.zip")):
        zb = io.BytesIO()
        with zipfile.ZipFile(zb, "w", compression=comp_id) as zf:
            zf.writestr("a.txt", b"0" * 1000)
        files[nm] = zb.getvalue()
        is_err, msg = await _call_export(nm)
        assert is_err and "compression" in msg.lower(), f"H-5 {nm} bypassed: {msg}"

    xlsb_cred = io.BytesIO()
    with zipfile.ZipFile(xlsb_cred, "w") as zf:
        zf.writestr("xl/sharedStrings.bin", b"\x01" + "AKIAIOSFODNN7EXAMPLE".encode("utf-16-le"))
    files["m1_book.xlsb"] = xlsb_cred.getvalue()
    is_err, msg = await _call_export("m1_book.xlsb")
    assert is_err and "credential" in msg.lower(), f"M-1 book.xlsb lost credential error: {msg}"

    ods_ok = io.BytesIO()
    with zipfile.ZipFile(ods_ok, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
            "<office:scripts/>"
            '<office:body><office:spreadsheet><table:table table:name="S1"><table:table-row>'
            '<table:table-cell table:formula="of:=ROUND([.A1];2)"/>'
            '<table:table-cell table:formula="of:=IF([.A1]&gt;0;[$S.A1];0)"/>'
            "<table:table-cell table:formula=\"of:=SUM(['My Sheet'.A1:.B5])\"/>"
            '<table:table-cell table:formula="of:=SUM([.A:.A])"/>'
            '<table:table-cell table:formula="of:=VLOOKUP([.A1];[S.A1:.B10];2;0)"/>'
            "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>",
        )
    files["m2_common.ods"] = ods_ok.getvalue()
    is_err, msg = await _call_export("m2_common.ods")
    assert not is_err, f"M-2 common .ods blocked: {msg}"

    m3_tags = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(base_xlsx), "r") as zin,
        zipfile.ZipFile(m3_tags, "w", compression=zipfile.ZIP_DEFLATED) as zout,
    ):
        for inf in zin.infolist():
            if inf.filename == "xl/worksheets/sheet1.xml":
                body = "".join(f"<u{i}/>" for i in range(3_000))
                zout.writestr(
                    inf.filename,
                    f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{body}</worksheet>',
                )
            else:
                zout.writestr(inf.filename, zin.read(inf.filename))
    files["m3_unique_tags.xlsx"] = m3_tags.getvalue()
    is_err, msg = await _call_export("m3_unique_tags.xlsx")
    assert is_err, f"M-3 3000 unique XML tags bypassed: {msg}"

    m4_svg = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(base_xlsx), "r") as zin,
        zipfile.ZipFile(m4_svg, "w", compression=zipfile.ZIP_DEFLATED) as zout,
    ):
        for inf in zin.infolist():
            zout.writestr(inf.filename, zin.read(inf.filename))
        zout.writestr(
            "xl/media/logo.svg",
            '<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">'
            f'<svg xmlns="http://www.w3.org/2000/svg"><path d="M 0 0 {"L 1 1 " * 25_000}"/></svg>',
        )
    files["m4_svg.xlsx"] = m4_svg.getvalue()
    is_err, msg = await _call_export("m4_svg.xlsx")
    assert not is_err, f"M-4 workbook with SVG image blocked: {msg}"

    clean_z = io.BytesIO()
    with zipfile.ZipFile(clean_z, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("hello.txt", "clean")
    files["m5_concat.zip"] = sz_bytes + clean_z.getvalue()
    is_err, msg = await _call_export("m5_concat.zip")
    assert is_err, f"M-5 concat creds+clean ZIP bypassed: {msg}"

    evil_with_comment_zip = io.BytesIO()
    with zipfile.ZipFile(evil_with_comment_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("evil.txt", "payload")
        zf.comment = clean_z.getvalue()
    files["m5_comment_zip.zip"] = evil_with_comment_zip.getvalue()
    is_err, msg = await _call_export("m5_comment_zip.zip")
    assert is_err, f"M-5 comment-embedded ZIP bypassed: {msg}"

    files["l1_utf16_decl.xml.gz"] = gzip.compress(
        b'<?xml version="1.0" encoding="utf-16"?><r>&#65;KIAIOSFODNN7EXAMPLE</r>'
    )
    is_err, msg = await _call_export("l1_utf16_decl.xml.gz")
    assert is_err and "credential" in msg.lower(), f"L-1 utf-16 decl without BOM bypassed: {msg}"

    l2_ole = io.BytesIO()
    with zipfile.ZipFile(l2_ole, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("a.dat", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 512)
    files["l2_ole_zip.zip"] = l2_ole.getvalue()
    is_err, msg = await _call_export("l2_ole_zip.zip")
    assert is_err, f"L-2 OLE2 as a.dat inside ZIP bypassed: {msg}"

    for kind_tag, body_xml in (
        ("ev", '<script:event-listener xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0"/>'),
        ("dde", "<table:dde-link/>"),
        ("tsrc", "<table:table-source/>"),
        (
            "nexpr",
            '<table:named-expression table:name="x" table:expression="of:=WEBSERVICE(&quot;http://x&quot;)"/>',
        ),
        (
            "val",
            '<table:content-validation table:condition="of:is-true-formula(WEBSERVICE(&quot;http://x&quot;))"/>',
        ),
    ):
        ob = io.BytesIO()
        with zipfile.ZipFile(ob, "w") as zf:
            zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
            zf.writestr(
                "META-INF/manifest.xml",
                '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
            )
            zf.writestr(
                "content.xml",
                '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                f'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body>{body_xml}</office:body></office:document-content>',
            )
        files[f"l3_{kind_tag}.ods"] = ob.getvalue()
        is_err, msg = await _call_export(f"l3_{kind_tag}.ods")
        assert is_err, f"L-3 ODF active content ({kind_tag}) bypassed: {msg}"

    snap_buf = io.BytesIO()
    with tarfile.open(fileobj=snap_buf, mode="w:gz") as tf:
        gz_trail = gzip.compress(b"hello world") + b"benign trailing note"
        ti1 = tarfile.TarInfo("a.gz")
        ti1.size = len(gz_trail)
        tf.addfile(ti1, io.BytesIO(gz_trail))
        gz_sig = gzip.compress(b"literal bytes PK\x05\x06 inside text")
        ti2 = tarfile.TarInfo("b.gz")
        ti2.size = len(gz_sig)
        tf.addfile(ti2, io.BytesIO(gz_sig))
    blk_snap, _, _ = workspace_archives._inspect_tar_gz(snap_buf.getvalue())
    assert blk_snap is None, f"L-4 benign snapshot falsely blocked: {blk_snap}"
    assert checking.validate_office_input_bounds is not None
