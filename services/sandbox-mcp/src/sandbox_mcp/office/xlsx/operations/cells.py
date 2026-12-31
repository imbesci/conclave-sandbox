from __future__ import annotations

from typing import Any

from sandbox_mcp.office.operation_spec import OpSpec
from sandbox_mcp.office.xlsx.styles import _normalize_duke_style
from sandbox_mcp.office.xlsx.workbook_edit import WorkbookEdit
from sandbox_mcp.office.xml_basics import col_letter


def set_cell(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    cell = str(op["cell"]).strip().upper()
    wrote_formula = edit.write_cell(
        sheet, cell, op.get("value"), allow_formula=bool(op.get("allow_formula", True))
    )
    if op.get("style"):
        sheet.set_cell_style(cell, _normalize_duke_style(op["style"]))
    return {"sheet": edit.name_of(sheet), "cell": cell, "formula": wrote_formula}


def set_cells(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    cells = op.get("cells") or {}
    allow_formula = bool(op.get("allow_formula", True))
    already_neutralized = len(edit.neutralized)
    for cell, value in cells.items():
        edit.write_cell(sheet, str(cell).strip().upper(), value, allow_formula=allow_formula)
    return {
        "sheet": edit.name_of(sheet),
        "count": len(cells),
        "neutralized": len(edit.neutralized) - already_neutralized,
    }


def append_rows(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    """Add rows under the used range. The first column holds labels, so it never takes a formula."""
    sheet = edit.sheet_for(op)
    rows = op.get("rows") or []
    allow_formulas = bool(op.get("allow_formulas", True))
    first_col = int(op.get("start_col", 1))
    used = sheet.used_range
    first_row = used[2] + 2 if used is not None else 1
    already_neutralized = len(edit.neutralized)
    for row, values in enumerate(rows, first_row):
        for offset, value in enumerate(values):
            cell = f"{col_letter(first_col + offset)}{row}"
            edit.write_cell(sheet, cell, value, allow_formula=allow_formulas and offset > 0)
    return {
        "sheet": edit.name_of(sheet),
        "rows_added": len(rows),
        "start_row": first_row,
        "neutralized": len(edit.neutralized) - already_neutralized,
    }
