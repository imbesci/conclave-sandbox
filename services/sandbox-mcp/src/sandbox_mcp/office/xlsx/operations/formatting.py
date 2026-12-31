from __future__ import annotations

from typing import Any

from sandbox_mcp.office.operation_spec import OpSpec
from sandbox_mcp.office.xlsx.styles import _normalize_duke_style
from sandbox_mcp.office.xlsx.workbook_edit import WorkbookEdit
from sandbox_mcp.office.xml_basics import col_letter

_NO_FILL = {"fill": {"fill_type": "none"}}


def clear_fill(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    """Clear the fill of a range, of one cell, or of everything in use."""
    sheet = edit.sheet_for(op)
    if not op.get("range") and op.get("cell"):
        cell = str(op["cell"]).strip().upper()
        sheet.set_cell_style(cell, _NO_FILL)
        return {"sheet": edit.name_of(sheet), "cell": cell}
    if op.get("range"):
        cells = str(op["range"]).strip().upper()
    else:
        cells = _used_cells(sheet.used_range)
    if op.get("range") or cells:
        sheet.set_range_style(cells, _NO_FILL)
    return {"sheet": edit.name_of(sheet), "range": cells}


def _used_cells(used: tuple[int, int, int, int] | None) -> str:
    if used is None:
        return ""
    top, left, bottom, right = used
    return f"{col_letter(left + 1)}{top + 1}:{col_letter(right + 1)}{bottom + 1}"


def set_cell_style(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    cell = str(op["cell"]).strip().upper()
    sheet.set_cell_style(cell, _normalize_duke_style(op["style"]))
    return {"sheet": edit.name_of(sheet), "cell": cell}


def set_range_style(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    cells = str(op["range"]).strip().upper()
    sheet.set_range_style(cells, _normalize_duke_style(op["style"]))
    return {"sheet": edit.name_of(sheet), "range": cells}


def set_column_width(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    col, width = int(op["col"]), float(op["width"])
    sheet.set_column_width(col, width)
    return {"sheet": edit.name_of(sheet), "col": col, "width": width}


def set_row_height(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    row, height = int(op["row"]), float(op["height"])
    sheet.set_row_height(row, height)
    return {"sheet": edit.name_of(sheet), "row": row, "height": height}


def merge_cells(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    sheet.merge_cells(str(op["range"]).strip().upper())
    return {"sheet": edit.name_of(sheet), "range": op["range"]}


def unmerge_cells(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    sheet.unmerge_cells(str(op["range"]).strip().upper())
    return {"sheet": edit.name_of(sheet), "range": op["range"]}


def freeze_panes(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.sheet_for(op)
    row, col = max(0, int(op.get("row", 1))), max(0, int(op.get("col", 0)))
    edit.freezes.append((sheet.name, row, col))
    return {"sheet": edit.name_of(sheet), "row": row, "col": col}
