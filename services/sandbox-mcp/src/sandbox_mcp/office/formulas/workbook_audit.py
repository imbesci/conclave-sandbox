from __future__ import annotations

from typing import Any

import duke_sheets

from sandbox_mcp.office.audit.streams import _DISALLOWED_EXCEL_AUTO_PREFIXES
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.xlsx.cells import _extract_named_range_defs
from sandbox_mcp.office.xml_basics import col_letter


def _audit_workbook_formulas(wb: duke_sheets.Workbook) -> list[dict[str, Any]]:
    """Audit EVERY defined name AND EVERY formula cell against the strict allow-list parser (C1, H3, N1)."""
    violations: list[dict[str, Any]] = []
    defs = _extract_named_range_defs(wb)
    all_names = {
        name for name, _ in defs if name and not name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES)
    }
    safe_names: set[str] = set()
    for name, refers_to in defs:
        if name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
            violations.append(
                {"kind": "auto_macro_defined_name", "name": name, "reason": "disallowed auto-macro name"}
            )
            continue
        reason = explain_unsafe_excel_formula(
            refers_to, allowed_names=all_names, require_leading_equals=False, allow_multi_area=True
        )
        if reason is not None:
            violations.append({"kind": "defined_name", "name": name, "reason": reason})
        else:
            safe_names.add(name)
    for sname in wb.sheet_names:
        ws = wb.get_sheet(sname)
        for fc in ws.formula_cells:
            f_text = fc.formula if str(fc.formula).startswith("=") else f"={fc.formula}"
            reason = explain_unsafe_excel_formula(
                f_text, allowed_names=safe_names, require_leading_equals=True
            )
            if reason is not None:
                ref = f"{col_letter(fc.col + 1)}{fc.row + 1}"
                violations.append({"kind": "cell_formula", "sheet": sname, "cell": ref, "reason": reason})
    return violations
