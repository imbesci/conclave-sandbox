from __future__ import annotations

import os
import tempfile
from typing import Any

import duke_sheets

from sandbox_mcp.office.formulas.new_functions import _normalize_xlfn_formula
from sandbox_mcp.office.formulas.safety import is_safe_excel_formula
from sandbox_mcp.office.xml_basics import escape_spreadsheet_text, is_number, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _INVALID_SHEET_CHARS_RE


def _validate_sheet_name(name: str, existing: list[str], *, ignore_existing: str | None = None) -> str:
    cleaned = strip_xml_ctrl(name).strip()
    if not cleaned or len(cleaned) > 31:
        raise ValueError("worksheet name must be 1..31 characters")
    if _INVALID_SHEET_CHARS_RE.search(cleaned):
        raise ValueError("worksheet name contains illegal characters")
    if cleaned.startswith("'") or cleaned.endswith("'"):
        raise ValueError("worksheet name cannot start or end with an apostrophe")
    lower_existing = {
        s.lower() for s in existing if ignore_existing is None or s.lower() != ignore_existing.lower()
    }
    if cleaned.lower() in lower_existing:
        raise ValueError("worksheet name already exists")
    return cleaned


def _calc_stats_dict(stats: Any) -> dict[str, Any]:
    return {
        "formula_count": int(stats.formula_count),
        "cells_calculated": int(stats.cells_calculated),
        "errors": int(stats.errors),
        "circular_references": int(stats.circular_references),
        "converged": bool(stats.converged),
    }


def _duke_save_bytes(wb: duke_sheets.Workbook) -> bytes:
    with tempfile.TemporaryDirectory(prefix="conclave-xlsx-") as td:
        out_path = os.path.join(td, "workbook.xlsx")
        wb.save(out_path)
        with open(out_path, "rb") as f:
            return f.read()


def _resolve_duke_sheet(
    wb: duke_sheets.Workbook,
    sheet: str | int | None,
    alias_map: dict[str, str] | None = None,
) -> duke_sheets.Worksheet:
    if sheet is None:
        return wb.get_sheet(0)
    if isinstance(sheet, int):
        return wb.get_sheet(sheet)
    s_name = str(sheet)
    if alias_map and s_name in alias_map:
        s_name = alias_map[s_name]
    if s_name in wb.sheet_names:
        return wb.get_sheet(s_name)
    raise ValueError("requested worksheet not found")


def _set_guarded_cell(
    ws: duke_sheets.Worksheet,
    cell_ref: str,
    val: Any,
    *,
    allow_formula: bool = True,
    allowed_names: set[str] | None = None,
    neutralized: list[dict[str, str]] | None = None,
) -> bool:
    """Write a cell into a DukeSheets worksheet with strict lexical formula validation, `_xlfn.` normalization,
    and explicit reporting of any formula neutralized into literal text (C1, H3, N8, N10)."""
    if val is None:
        ws.set_cell(cell_ref, None)
        return False
    if isinstance(val, str):
        if allow_formula and is_safe_excel_formula(val, allowed_names=allowed_names):
            ws.set_formula(cell_ref, _normalize_xlfn_formula(val))
            return True
        if val.lstrip(" \t\r\n").startswith("=") and neutralized is not None:
            neutralized.append(
                {"sheet": ws.name, "cell": cell_ref, "reason": "disallowed_or_disabled_formula"}
            )
        ws.set_cell(cell_ref, escape_spreadsheet_text(val))
        return False
    if isinstance(val, bool) or is_number(val):
        ws.set_cell(cell_ref, val)
        return False
    ws.set_cell(cell_ref, escape_spreadsheet_text(str(val)))
    return False


def _extract_named_range_defs(wb: duke_sheets.Workbook) -> list[tuple[str, str]]:
    """Extract `(name, refers_to)` pairs from `duke_sheets` `NamedRange` objects (N1, C1)."""
    out: list[tuple[str, str]] = []
    for nr in wb.named_ranges:
        if hasattr(nr, "name") and hasattr(nr, "refers_to"):
            out.append((str(nr.name), str(nr.refers_to)))
            continue
        name = str(nr)
        info = wb.get_named_range(name)
        if info is None:
            continue
        if isinstance(info, str):
            out.append((name, info))
        elif hasattr(info, "refers_to"):
            out.append((name, str(info.refers_to)))
        elif isinstance(info, dict) and "refers_to" in info:
            out.append((name, str(info["refers_to"])))
    return out
