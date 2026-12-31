from __future__ import annotations

import re
from typing import Any

import duke_sheets

from sandbox_mcp.office.audit.xlsx_parts import _audit_xlsx_xml_formulas
from sandbox_mcp.office.formulas.workbook_audit import _audit_workbook_formulas
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xlsx.cells import (
    _calc_stats_dict,
    _duke_save_bytes,
    _set_guarded_cell,
    _validate_sheet_name,
)
from sandbox_mcp.office.xlsx.provenance_sheet import _write_provenance_sheet
from sandbox_mcp.office.xlsx.styles import (
    _STYLE_HEADER,
    _STYLE_MUTED,
    _STYLE_NUM,
    _STYLE_PCT,
    _STYLE_SUBHEADER,
    _STYLE_TITLE,
    _STYLE_TOTAL_NUM,
    _STYLE_TOTAL_PCT,
    _normalize_duke_style,
)
from sandbox_mcp.office.xml_basics import col_letter, escape_spreadsheet_text, is_number
from sandbox_mcp.office.zip_files.parts import _read_zip_parts
from sandbox_mcp.pptx_builder.number_format import shown_decimals
from sandbox_mcp.sandbox_helpers.column_meaning import adds_up

_PCT_SIGN_RE = re.compile(r"%|(?<![a-z])pct(?![a-z])")


_RATE_WORD_RE = re.compile(r"(?<![a-z])(?:rate|margin)s?(?![a-z])")


_MONEY = r"(?:[$€£¥]|(?<![a-z])(?:usd|eur|gbp|jpy|chf|cad|aud)(?![a-z]))"


_AMOUNT_RE = re.compile(rf"run[\s_-]*rate|margin[\s_-]*(?:loan|call|debt|balance)|margin.*{_MONEY}")


_PLAIN_RATE_RE = re.compile(rf"(?:fx|forex|exchange|currency)[\s_-]*rate|{_MONEY}|(?<![a-z])bps?(?![a-z])")


def _rate_column(header: str, values: list[float]) -> tuple[bool, bool]:
    """Whether a column holds rates (averaged in a total, not added up), and whether to show them as percentages.

    The percent format multiplies by 100, so it only fits fractions: 0.055, not 5.5 or an amount. A header with a
    percent sign may go past 100% (1.35 is 135%); from 2 up the values are read as percentage points already."""
    name = header.lower()
    if _PCT_SIGN_RE.search(name):
        return True, all(abs(v) < 2 for v in values)
    if not _RATE_WORD_RE.search(name) or _AMOUNT_RE.search(name):
        return False, False
    return True, not _PLAIN_RATE_RE.search(name) and all(abs(v) <= 1 for v in values)


def _number_style(base: dict[str, Any], values: list[float]) -> dict[str, Any]:
    """`base` (one of the number or percent styles) with as many decimals as `values` need."""
    if base in (_STYLE_PCT, _STYLE_TOTAL_PCT):
        code = "0." + "0" * (shown_decimals(values, 3, computed=2) - 2) + "%"
    else:
        code = "#,##0." + "0" * shown_decimals(values, 2)
    return _normalize_duke_style({**base, "number_format": code})


def create_xlsx(
    *,
    title: str,
    subtitle: str = "",
    tables: list[dict[str, Any]] | None = None,
    assumptions: list[dict[str, Any]] | None = None,
    sheets: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "financial_model_xlsx",
) -> tuple[bytes, dict[str, Any]]:
    """Create a styled, calculated, byte-deterministic `.xlsx` workbook via Extend-HQ DukeSheets."""
    wb = duke_sheets.Workbook()
    if sheets:
        sheet_specs = sheets
    else:
        sheet_specs = [
            {
                "name": "Financial Model",
                "title": title,
                "subtitle": subtitle or "Board-Ready Financial Model",
                "tables": tables
                or [
                    {
                        "name": "Summary Metrics",
                        "columns": ["Metric", "Current", "Stress (+200bp)", "Variance"],
                        "rows": [["Total Exposure", 15.0, 18.0, "=C7-B7"]],
                        "total_row": True,
                    }
                ],
                "assumptions": assumptions or [],
            }
        ]

    created_names: list[str] = []
    for spec in sheet_specs:
        sname = _validate_sheet_name(str(spec.get("name") or "Sheet"), created_names)
        created_names.append(sname)
        ws_idx = wb.add_sheet(sname)
        ws = wb.get_sheet(ws_idx)
        stitle = str(spec.get("title") or title)
        ssub = str(spec.get("subtitle") or subtitle or "Board-Ready Financial Model")

        ws.set_cell("A1", escape_spreadsheet_text(stitle))
        ws.set_cell_style("A1", _STYLE_TITLE)
        ws.set_cell("A2", escape_spreadsheet_text(ssub))
        ws.set_cell_style("A2", _STYLE_MUTED)
        ws.set_cell("A3", escape_spreadsheet_text(provenance.watermark))
        ws.set_cell_style("A3", _STYLE_MUTED)

        r = 5
        max_cols = 4
        spec_tables = spec.get("tables")
        if spec_tables is None and ("columns" in spec or "rows" in spec):
            spec_tables = [
                {
                    "name": spec.get("table_name") or "",
                    "columns": spec.get("columns") or [],
                    "rows": spec.get("rows") or [],
                    "total_row": spec.get("total_row", False),
                }
            ]
        for tbl in spec_tables or []:
            cols = list(tbl.get("columns") or [])
            max_cols = max(max_cols, len(cols))
            if tbl.get("name"):
                ws.set_cell(f"A{r}", escape_spreadsheet_text(str(tbl["name"])))
                ws.set_cell_style(f"A{r}", _STYLE_SUBHEADER)
                r += 1
            for ci, col in enumerate(cols, start=1):
                ref = f"{col_letter(ci)}{r}"
                ws.set_cell(ref, escape_spreadsheet_text(str(col)))
                ws.set_cell_style(ref, _STYLE_HEADER)
            r += 1
            data_start = r
            numeric_cells: dict[int, list[str]] = {}
            has_formula = False
            for data_row in tbl.get("rows") or []:
                for ci, val in enumerate(data_row, start=1):
                    ref = f"{col_letter(ci)}{r}"
                    can_formula = ci >= 2
                    wrote_formula = _set_guarded_cell(ws, ref, val, allow_formula=can_formula)
                    has_formula = has_formula or wrote_formula
                    if is_number(val) or wrote_formula:
                        numeric_cells.setdefault(ci, []).append(ref)
                r += 1
            if has_formula:
                wb.calculate()
            rate_cols: dict[int, tuple[bool, bool]] = {}
            col_values: dict[int, list[float]] = {}
            for ci, refs in numeric_cells.items():
                results = [ws.get_calculated_value(ref) for ref in refs]
                values = [v.as_number() for v in results if v.is_number]
                col_values[ci] = values
                rate_cols[ci] = _rate_column(str(cols[ci - 1]) if ci - 1 < len(cols) else "", values)
                style = _number_style(_STYLE_PCT if rate_cols[ci][1] else _STYLE_NUM, values)
                for ref in refs:
                    ws.set_cell_style(ref, style)
            data_end = r - 1
            if tbl.get("total_row", False) and data_end >= data_start:
                ws.set_cell(f"A{r}", "Total")
                ws.set_cell_style(f"A{r}", _STYLE_SUBHEADER)
                for ci in range(2, len(cols) + 1):
                    col_l = col_letter(ci)
                    ref = f"{col_l}{r}"
                    header = str(cols[ci - 1])
                    if ci in rate_cols and (rate_cols[ci][0] or adds_up(header, col_values[ci])):
                        is_rate, is_pct = rate_cols[ci]
                        func = "AVERAGE" if is_rate else "SUM"
                        ws.set_formula(ref, f"={func}({col_l}{data_start}:{col_l}{data_end})")
                        ws.set_cell_style(
                            ref,
                            _number_style(_STYLE_TOTAL_PCT if is_pct else _STYLE_TOTAL_NUM, col_values[ci]),
                        )
                    else:
                        ws.set_cell(ref, "")
                        ws.set_cell_style(ref, _STYLE_SUBHEADER)
                r += 2
            else:
                r += 1

        for a_idx, a in enumerate(spec.get("assumptions") or []):
            if a_idx == 0:
                for ci, hdr in enumerate(("Model Assumptions", "Value", "Notes"), start=1):
                    ws.set_cell(f"{col_letter(ci)}{r}", hdr)
                    ws.set_cell_style(f"{col_letter(ci)}{r}", _STYLE_HEADER)
                r += 1
            ws.set_cell(f"A{r}", escape_spreadsheet_text(str(a.get("name", ""))))
            val = a.get("value")
            _set_guarded_cell(ws, f"B{r}", val, allow_formula=False)
            if is_number(val):
                is_pct = _rate_column(str(a.get("name", "")), [val])[1]
                ws.set_cell_style(f"B{r}", _number_style(_STYLE_PCT if is_pct else _STYLE_NUM, [val]))
            ws.set_cell(f"C{r}", escape_spreadsheet_text(str(a.get("note", ""))))
            ws.set_cell_style(f"C{r}", _STYLE_MUTED)
            r += 1

        ws.set_column_width(0, 28.0)
        for ci in range(1, max(4, max_cols)):
            ws.set_column_width(ci, 18.0)

    if wb.sheet_names and wb.sheet_names[0] == "Sheet1" and len(wb.sheet_names) > 1:
        wb.remove_sheet(0)

    _write_provenance_sheet(wb, title, provenance, prefer_existing_provenance=True)
    violations = _audit_workbook_formulas(wb)
    if violations:
        raise ValueError("workbook contains disallowed formulas")

    calc_stats = _calc_stats_dict(wb.calculate())
    raw_bytes = _duke_save_bytes(wb)
    if _audit_xlsx_xml_formulas(_read_zip_parts(raw_bytes)):
        raise ValueError("workbook contains disallowed formulas")
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template=template,
        processor="extend-hq/duke-sheets",
        ensure_calc_on_load=True,
    )
    verify_wb = duke_sheets.Workbook.from_bytes(final_bytes)
    return final_bytes, {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "sheet_names": list(verify_wb.sheet_names),
        "calculation": calc_stats,
    }
