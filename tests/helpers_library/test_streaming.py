from __future__ import annotations

from pathlib import Path

import pytest
from sandbox_mcp.sandbox_helpers import cells, excel_report


@pytest.mark.asyncio
async def test_disguised_files_memory_old_archives_properties_and_streaming(tmp_path: Path) -> None:
    """Opus 5.6 v5 regressions through real `server.create()` `export` tool:
    - H-1: tar+ZIP, gzip+ZIP, gzip(tar+ZIP), nested polyglots (creds & WEBSERVICE) ALL BLOCKED
    - H-2: crafted XML OOM vectors (unknown names, nested <f> children, .rels junk, CT junk, repeated bad formulas,
           excessive definedNames) ALL BLOCKED in O(1) RAM
    - H-3: binary .xlsb exports refused outright (with .xlsx guidance)
    - M-1: old-style v7 tar (top-level, renamed, nested in ZIP) audited; corrupt .tar rejected; clean v7 tar allowed
    - M-2: Word DDE field hidden under docProps/d.xml BLOCKED
    - M-3: concurrent large .csv.gz / .tar.gz exports stream in O(1) RAM; secrets inside caught
    - L-1..L-4: LET braces + Unicode, renamed ws.title keeps cm='1', missing rel / %31 / 1k leading spaces, UTF-32-LE BOM."""
    import asyncio
    import contextlib
    import gzip
    import io
    import tarfile
    import tracemalloc
    import zipfile
    from types import SimpleNamespace

    from mcp.types import TextContent
    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.office.formulas import safety

    assert (
        cells.Formula("=LET(x,{1,2},y,3,SUM(x)+y)").expr
        == "=_xlfn.LET(_xlpm.x,{1,2},_xlpm.y,3,SUM(_xlpm.x)+_xlpm.y)"
    )
    assert cells.Formula("=LET(é,1,é+2)").expr == "=_xlfn.LET(_xlpm.é,1,_xlpm.é+2)"
    assert safety.is_safe_excel_formula("=_xlfn.LET(_xlpm.x,{1,2},_xlpm.y,3,SUM(_xlpm.x)+_xlpm.y)")

    ren_path = tmp_path / "renamed_da.xlsx"
    ren_rep = excel_report.ExcelReport("Ren")
    ren_ws = ren_rep.add_sheet("Draft")
    ren_rep.add_table(
        ren_ws,
        [{"Name": "A", "Val": 10, "Filtered": None}],
        formulas={"Filtered": "=FILTER(B2:B10,B2:B10>0)"},
    )
    ren_ws.title = "Final Model"
    ren_rep.save(str(ren_path))
    with zipfile.ZipFile(ren_path, "r") as zf:
        assert "xl/metadata.xml" in zf.namelist()
        assert b'cm="1"' in zf.read("xl/worksheets/sheet1.xml")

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

    clean_p = tmp_path / "clean_v5.xlsx"
    excel_report.write_excel(str(clean_p), {"S1": [{"A": 1, "B": 2}]})
    clean_xlsx = clean_p.read_bytes()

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

    small_tar_buf = io.BytesIO()
    with tarfile.open(fileobj=small_tar_buf, mode="w:") as tf:
        ti = tarfile.TarInfo("ok.txt")
        ti.size = 2
        tf.addfile(ti, io.BytesIO(b"ok"))
    small_tar = small_tar_buf.getvalue()
    small_gz = gzip.compress(b"hello world")

    poly_cases = {
        "tar_cred.tar": small_tar + cred_zip,
        "gz_cred.gz": small_gz + cred_zip,
        "tar_evil.zip": small_tar + evil_xlsx,
        "gz_evil.gz": small_gz + evil_xlsx,
        "gz_inner_tar_evil.tar.gz": gzip.compress(small_tar + evil_xlsx),
    }
    nested_poly_z = io.BytesIO()
    with zipfile.ZipFile(nested_poly_z, "w") as zf:
        zf.writestr("inner.gz", small_gz + evil_xlsx)
    poly_cases["nested_poly.zip"] = nested_poly_z.getvalue()
    for fname, payload in poly_cases.items():
        files[fname] = payload
        is_err, msg = await _call_export(fname)
        assert is_err, f"H-1 polyglot {fname} exported OK: {msg}"

    oom_cases: dict[str, bytes] = {}
    for label, part_name, body in (
        (
            "oom_unknown_names.xlsx",
            "xl/worksheets/sheet1.xml",
            (
                f'<worksheet xmlns="{ns}"><sheetData>'
                + "".join(f'<row r="{i}"><c r="A{i}"><f>zzzz{i}</f></c></row>' for i in range(1, 50_000))
                + "</sheetData></worksheet>"
            ).encode(),
        ),
        (
            "oom_nested_f_children.xlsx",
            "xl/worksheets/sheet1.xml",
            (
                f'<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1"><f>'
                + ("<x/>" * 50_000)
                + "</f></c></row></sheetData></worksheet>"
            ).encode(),
        ),
        (
            "oom_bad_formulas.xlsx",
            "xl/worksheets/sheet1.xml",
            (
                f'<worksheet xmlns="{ns}"><sheetData>'
                + ('<row r="1"><c r="A1"><f>@</f></c></row>' * 50_000)
                + "</sheetData></worksheet>"
            ).encode(),
        ),
        (
            "oom_ct_junk.xlsx",
            "[Content_Types].xml",
            (
                b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                + (b"<j/>" * 700_000)
                + b"</Types>"
            ),
        ),
        (
            "oom_rels_junk.xlsx",
            "_rels/.rels",
            (
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + (b"<j/>" * 700_000)
                + b"</Relationships>"
            ),
        ),
    ):
        zb = io.BytesIO()
        with zipfile.ZipFile(zb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            if part_name != "[Content_Types].xml":
                zf.writestr(
                    "[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
                )
            zf.writestr(part_name, body)
        oom_cases[label] = zb.getvalue()
        del body
    for fname, payload in oom_cases.items():
        files[fname] = payload
        tracemalloc.start()
        is_err, msg = await _call_export(fname)
        _cur, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()
        assert is_err, f"H-2 crafted {fname} exported OK: {msg}"
        assert peak < 50_000_000, f"H-2 {fname} heap too high: {peak / 1_000_000:.1f} MB"

    xlsb_buf = io.BytesIO()
    with zipfile.ZipFile(xlsb_buf, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Override PartName="/xl/workbook.bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>'
            "</Types>",
        )
        zf.writestr("xl/workbook.bin", b"\x83\x00\x01biff12")
    for fname in ("Model.xlsb", "Model_disguised.xlsx", "Model_noext"):
        files[fname] = xlsb_buf.getvalue()
        is_err, msg = await _call_export(fname)
        assert is_err and ".xlsx" in msg, f"H-3 {fname} not refused with .xlsx guidance: {msg}"

    def _make_v7_tar(entries: list[tuple[str, bytes]]) -> bytes:
        chunks: list[bytes] = []
        for ename, edata in entries:
            hdr = bytearray(512)
            hdr[0 : len(ename)] = ename.encode("ascii")
            hdr[100:108] = b"0000644\x00"
            hdr[108:116] = b"0000000\x00"
            hdr[116:124] = b"0000000\x00"
            hdr[124:136] = f"{len(edata):011o}\x00".encode("ascii")
            hdr[136:148] = b"00000000000\x00"
            hdr[148:156] = b"        "
            hdr[156:157] = b"0"
            chk = sum(hdr)
            hdr[148:156] = f"{chk:06o}\x00 ".encode("ascii")
            chunks.append(bytes(hdr))
            chunks.append(edata)
            rem = len(edata) % 512
            if rem:
                chunks.append(b"\x00" * (512 - rem))
        chunks.append(b"\x00" * 1024)
        return b"".join(chunks)

    v7_evil = _make_v7_tar([("evil.xlsx", evil_xlsx), ("pad.bin", b"A" * 70_000)])
    assert v7_evil[257:262] != b"ustar"
    files["v7_evil.tar"] = v7_evil
    files["v7_evil.bin"] = v7_evil
    v7_in_zip = io.BytesIO()
    with zipfile.ZipFile(v7_in_zip, "w") as zf:
        zf.writestr("payload.dat", v7_evil)
    files["v7_in_zip.zip"] = v7_in_zip.getvalue()
    for fname in ("v7_evil.tar", "v7_evil.bin", "v7_in_zip.zip"):
        is_err, msg = await _call_export(fname)
        assert is_err and "WEBSERVICE" in msg, f"M-1 v7 tar {fname} bypassed: {msg}"

    v7_clean = _make_v7_tar([("clean.xlsx", clean_xlsx)])
    assert v7_clean[257:262] != b"ustar"
    files["v7_clean.tar"] = v7_clean
    is_err, msg = await _call_export("v7_clean.tar")
    assert not is_err, f"clean v7 tar blocked: {msg}"

    files["corrupt.tar"] = b"definitely not a tar archive"
    is_err, msg = await _call_export("corrupt.tar")
    assert is_err, f"corrupt .tar exported OK: {msg}"

    wns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    dde_docx = io.BytesIO()
    with zipfile.ZipFile(dde_docx, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr("word/document.xml", f'<w:document xmlns:w="{wns}"><w:body><w:p/></w:body></w:document>')
        zf.writestr(
            "docProps/d.xml",
            f'<w:p xmlns:w="{wns}"><w:fldSimple w:instr="DDEAUTO c:\\\\windows\\\\system32\\\\cmd.exe /c calc"/></w:p>',
        )
    files["docprops_dde.docx"] = dde_docx.getvalue()
    is_err, msg = await _call_export("docprops_dde.docx")
    assert is_err, f"M-2 docProps Word DDE exported OK: {msg}"

    csv_line = b"2026-01-01,ItemA,123.45,USD,note\n"
    csv_gz_clean = gzip.compress(csv_line * 600_000)
    files["big1.csv.gz"] = csv_gz_clean
    files["big2.csv.gz"] = csv_gz_clean
    tracemalloc.start()
    r1, r2 = await asyncio.gather(_call_export("big1.csv.gz"), _call_export("big2.csv.gz"))
    _cur, peak = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    assert not r1[0] and not r2[0], f"M-3 concurrent clean .csv.gz failed: {r1}, {r2}"
    assert peak < 40_000_000, f"M-3 streaming .csv.gz heap too high: {peak / 1_000_000:.1f} MB"

    csv_gz_secret = gzip.compress((csv_line * 100_000) + b"AKIAIOSFODNN7EXAMPLE\n" + (csv_line * 100_000))
    files["secret.csv.gz"] = csv_gz_secret
    is_err, msg = await _call_export("secret.csv.gz")
    assert is_err and "credential" in msg.lower(), f"M-3 secret inside .csv.gz missed: {msg}"

    miss_rel = io.BytesIO()
    with zipfile.ZipFile(miss_rel, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/missing.xml"/>'
            "</Relationships>",
        )
        zf.writestr("xl/workbook.xml", f'<workbook xmlns="{ns}"/>')
    files["missing_rel.xlsx"] = miss_rel.getvalue()
    is_err, msg = await _call_export("missing_rel.xlsx")
    assert is_err, f"L-3 missing rel target exported OK: {msg}"

    ws_spaces = io.BytesIO()
    with zipfile.ZipFile(ws_spaces, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr("xl/workbook.xml", f'<workbook xmlns="{ns}"/>')
        zf.writestr("xl/s%31.dat", (b" " * 1_000) + evil_sheet)
    files["spaces_s31.xlsx"] = ws_spaces.getvalue()
    is_err, msg = await _call_export("spaces_s31.xlsx")
    assert is_err and "WEBSERVICE" in msg, f"L-3 1k-space s%31.dat bypassed: {msg}"

    utf32_secret = b"\xff\xfe\x00\x00" + "AWS_KEY=AKIAIOSFODNN7EXAMPLE\n".encode("utf-32-le")
    files["utf32.txt"] = utf32_secret
    files["utf32.txt.gz"] = gzip.compress(utf32_secret)
    u32_z = io.BytesIO()
    with zipfile.ZipFile(u32_z, "w") as zf:
        zf.writestr("note.txt", utf32_secret)
    files["utf32.zip"] = u32_z.getvalue()
    for fname in ("utf32.txt", "utf32.txt.gz", "utf32.zip"):
        is_err, msg = await _call_export(fname)
        assert is_err and "credential" in msg.lower(), f"L-4 UTF-32-LE BOM secret {fname} missed: {msg}"
