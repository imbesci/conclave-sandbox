from __future__ import annotations

import os
from pathlib import Path

import pytest
from sandbox_mcp.sandbox_helpers import cells, charts, csv_files, excel_report, number_text, tables, waterfall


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


def test_sorted_tables_totals_column_settings_types_and_sheets(tmp_path: Path) -> None:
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


def test_formula_security_and_finance_parity() -> None:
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
