from __future__ import annotations

import csv
import io
import json
import re
from typing import Any

import duke_sheets

from sandbox_mcp.office.docx.inspecting import _enforce_inspect_total_budget
from sandbox_mcp.office.limits import MAX_INSPECT_JSON_BYTES, MAX_INSPECT_SHEETS, MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.xlsx.cells import _calc_stats_dict, _extract_named_range_defs, _resolve_duke_sheet
from sandbox_mcp.office.xml_basics import col_letter
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.properties import _extract_file_custom_properties
from sandbox_mcp.sandbox_helpers.csv_files import CSV_SAMPLE_CHARS, csv_separator

_CSV_NUMBER_RE = re.compile(r"-?(?:0|[1-9][0-9]{0,14})(?:\.[0-9]{1,15})?")


def _open_csv(data: bytes) -> duke_sheets.Workbook:
    """A CSV with its cells as written. DukeSheets' own import turns 1 into TRUE, 00123 into 123 and 1E5 into 100000."""
    text = data.decode("utf-8", errors="replace").removeprefix("\ufeff")
    separator = csv_separator(text[:CSV_SAMPLE_CHARS])
    csv.field_size_limit(MAX_OFFICE_INPUT_BYTES)
    wb = duke_sheets.Workbook()
    ws = wb.get_sheet(0)
    for r, row in enumerate(csv.reader(io.StringIO(text, newline=""), delimiter=separator)):
        for c, value in enumerate(map(str.strip, row)):
            if not value:
                continue
            ref = f"{col_letter(c + 1)}{r + 1}"
            if separator == "," and _CSV_NUMBER_RE.fullmatch(value):
                ws.set_cell(ref, float(value))
                if ws.get_formatted_value_at(r, c) == value:
                    continue
            ws.set_cell(ref, value)
    return wb


def _describe_sheets(
    max_rows: int,
    max_cols: int,
    wb,
    target_names,
    sheets_out: list[dict[str, Any]],
    formula_errors: list[dict[str, Any]],
    truncated,
):
    used_chars = 0

    for sname in target_names:
        if used_chars >= MAX_INSPECT_JSON_BYTES:
            truncated = True
            break
        ws = _resolve_duke_sheet(wb, sname)
        ur = ws.used_range
        rows_out: list[dict[str, Any]] = []
        if ur is not None:
            r0, c0, r1, c1 = ur
            if (r1 - r0 + 1) > max_rows or (c1 - c0 + 1) > max_cols:
                truncated = True
            r_end = min(r1, r0 + max_rows - 1)
            c_end = min(c1, c0 + max_cols - 1)
            for r in range(r0, r_end + 1):
                if used_chars >= MAX_INSPECT_JSON_BYTES:
                    truncated = True
                    break
                cells_in_row: list[dict[str, Any]] = []
                for c in range(c0, c_end + 1):
                    cv = ws.get_cell_at(r, c)
                    f_str = ws.get_formula_at(r, c)
                    if cv.is_empty and not f_str:
                        continue
                    ref = f"{col_letter(c + 1)}{r + 1}"
                    py_val = cv.to_python()
                    if isinstance(py_val, str) and len(py_val) > 300:
                        py_val = py_val[:300]
                        truncated = True
                    entry: dict[str, Any] = {"cell": ref, "value": py_val}
                    fmt_v = ws.get_formatted_value_at(r, c)
                    if fmt_v:
                        entry["formatted"] = fmt_v[:300]
                    if f_str:
                        entry["formula"] = f_str[:300]
                        calc_v = ws.get_calculated_value_at(r, c)
                        if calc_v.is_error:
                            err_s = calc_v.as_error()
                            entry["error"] = err_s
                            if len(formula_errors) < 50:
                                formula_errors.append(
                                    {"sheet": sname, "cell": ref, "formula": f_str[:120], "error": err_s}
                                )
                        else:
                            entry["calculated"] = calc_v.to_python()
                    cells_in_row.append(entry)
                if cells_in_row:
                    row_obj = {"row": r + 1, "cells": cells_in_row}
                    row_sz = len(json.dumps(row_obj, default=str))
                    if used_chars + row_sz > MAX_INSPECT_JSON_BYTES and rows_out:
                        truncated = True
                        break
                    rows_out.append(row_obj)
                    used_chars += row_sz

        sheets_out.append(
            {
                "name": ws.name,
                "visibility": str(ws.visibility),
                "used_range": (
                    f"{col_letter(ur[1] + 1)}{ur[0] + 1}:{col_letter(ur[3] + 1)}{ur[2] + 1}" if ur else None
                ),
                "formula_count": ws.formula_count,
                "table_count": ws.table_count,
                "chart_count": ws.chart_count,
                "comment_count": ws.comment_count,
                "merged_regions": list(ws.merged_regions)[:50],
                "rows": rows_out,
            }
        )
    return truncated


def inspect_xlsx(
    data: bytes,
    *,
    filename: str | None = None,
    sheet_name: str | None = None,
    max_rows: int = 100,
    max_cols: int = 30,
    recalculate: bool = True,
) -> dict[str, Any]:
    """Inspect an Excel/CSV workbook using Extend-HQ DukeSheets with strict total-output budget (M7)."""
    validate_office_input_bounds(data)
    if (filename or "").lower().endswith(".csv"):
        wb = _open_csv(data)
    else:
        wb = duke_sheets.Workbook.from_bytes(data)

    calc_stats = _calc_stats_dict(wb.calculate()) if recalculate else None
    all_sheet_names = list(wb.sheet_names)
    target_names = [sheet_name] if sheet_name else all_sheet_names[:MAX_INSPECT_SHEETS]
    sheets_out: list[dict[str, Any]] = []
    formula_errors: list[dict[str, Any]] = []
    truncated = not sheet_name and len(all_sheet_names) > MAX_INSPECT_SHEETS
    truncated = _describe_sheets(max_rows, max_cols, wb, target_names, sheets_out, formula_errors, truncated)

    nr_defs = [{"name": n, "refers_to": r[:200]} for n, r in _extract_named_range_defs(wb)[:50]]
    out = {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "sheet_names": all_sheet_names[:200],
        "named_ranges": nr_defs,
        "calculation": calc_stats,
        "formula_errors": formula_errors,
        "file_custom_properties": _extract_file_custom_properties(data, max_items=40),
        "truncated": truncated,
        "sheets": sheets_out,
    }
    return _enforce_inspect_total_budget(out, list_key="sheets")
