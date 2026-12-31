from __future__ import annotations

from dataclasses import dataclass
from typing import Any

import duke_sheets

from sandbox_mcp.office.formulas.references import _parse_col_1based, _shift_formula_row_refs
from sandbox_mcp.office.operation_spec import OpSpec
from sandbox_mcp.office.xlsx.workbook_edit import WorkbookEdit
from sandbox_mcp.office.xml_basics import col_letter

_MAX_SORTED_ROWS = 20_000


@dataclass(frozen=True)
class _SortArea:
    first_row: int
    last_row: int
    sort_col: int
    first_col: int
    last_col: int

    @property
    def rows(self) -> range:
        return range(self.first_row, self.last_row + 1)

    @property
    def cols(self) -> range:
        return range(self.first_col, self.last_col + 1)


@dataclass(frozen=True)
class _CellCopy:
    col: int
    formula: str | None
    value: Any
    style: Any


@dataclass(frozen=True)
class _RowCopy:
    row: int
    sort_value: Any
    cells: list[_CellCopy]

    @property
    def is_blank(self) -> bool:
        return self.sort_value is None or (isinstance(self.sort_value, str) and not self.sort_value.strip())

    @property
    def sort_key(self) -> tuple[int, float, str]:
        """Numbers before text, and text without regard to case."""
        if isinstance(self.sort_value, (int, float)) and not isinstance(self.sort_value, bool):
            return (0, float(self.sort_value), "")
        return (1, 0.0, str(self.sort_value).casefold())


def sort_rows(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    """Sort rows by one column. Blank rows go last in either direction."""
    sheet = edit.sheet_for(op)
    first_row, last_row, sort_col, descending = _read_sort(op)
    used = sheet.used_range
    if used is None:
        return {"sheet": edit.name_of(sheet), "rows_sorted": 0}
    first_col, last_col = _sorted_columns(op, sort_col, used_cols=used[3] + 1)
    area = _SortArea(first_row, last_row, sort_col, first_col, last_col)
    _refuse_merged_rows(sheet, area)
    if any(sheet.get_formula_at(row - 1, sort_col - 1) is not None for row in area.rows):
        edit.workbook.calculate()

    copies = [_copy_row(sheet, row, area) for row in area.rows]
    filled = sorted(
        (copy for copy in copies if not copy.is_blank), key=lambda copy: copy.sort_key, reverse=descending
    )
    ordered = filled + [copy for copy in copies if copy.is_blank]
    for row, copy in zip(area.rows, ordered, strict=True):
        _write_row(edit, sheet, row, copy)
    return {
        "sheet": edit.name_of(sheet),
        "start_row": first_row,
        "end_row": last_row,
        "sort_by_column": col_letter(sort_col),
        "order": "desc" if descending else "asc",
        "rows_sorted": len(ordered),
    }


def _read_sort(op: OpSpec) -> tuple[int, int, int, bool]:
    first_row, last_row = int(op["start_row"]), int(op["end_row"])
    if first_row < 1 or last_row < first_row:
        raise ValueError(f"invalid sort_rows row range: {first_row}..{last_row}")
    if last_row - first_row + 1 > _MAX_SORTED_ROWS:
        raise ValueError("sort_rows range exceeds 20,000 rows")
    sort_col = _parse_col_1based(op.get("sort_by_column", op.get("column", op.get("col"))))
    order = str(op.get("order") or "asc").strip().lower()
    if order not in ("asc", "ascending", "desc", "descending"):
        raise ValueError(f"invalid sort_rows order: {order!r} (use 'asc' or 'desc')")
    return first_row, last_row, sort_col, order.startswith("desc")


def _sorted_columns(op: OpSpec, sort_col: int, *, used_cols: int) -> tuple[int, int]:
    first_col = _parse_col_1based(op["start_col"]) if op.get("start_col") is not None else 1
    last_col = _parse_col_1based(op["end_col"]) if op.get("end_col") is not None else max(used_cols, sort_col)
    if not first_col <= sort_col <= last_col:
        raise ValueError("sort_by_column must lie within [start_col, end_col]")
    return first_col, last_col


def _refuse_merged_rows(sheet: duke_sheets.Worksheet, area: _SortArea) -> None:
    for merged in sheet.merged_regions:
        if merged.end_row >= area.first_row - 1 and merged.start_row <= area.last_row - 1:
            raise ValueError(f"cannot sort rows overlapping merged region {merged.range}")


def _copy_row(sheet: duke_sheets.Worksheet, row: int, area: _SortArea) -> _RowCopy:
    cells = [
        _CellCopy(
            col,
            sheet.get_formula_at(row - 1, col - 1),
            sheet.get_cell_at(row - 1, col - 1).to_python(),
            sheet.get_cell_style_at(row - 1, col - 1),
        )
        for col in area.cols
    ]
    sorted_by = cells[area.sort_col - area.first_col]
    sort_value = sorted_by.value
    if sorted_by.formula is not None:
        sort_value = sheet.get_calculated_value_at(row - 1, area.sort_col - 1).to_python()
    return _RowCopy(row, sort_value, cells)


def _write_row(edit: WorkbookEdit, sheet: duke_sheets.Worksheet, row: int, copy: _RowCopy) -> None:
    for cell in copy.cells:
        ref = f"{col_letter(cell.col)}{row}"
        if cell.formula is not None:
            shifted = _shift_formula_row_refs(cell.formula, copy.row, row)
            edit.write_cell(sheet, ref, shifted, allow_formula=True)
        else:
            sheet.set_cell(ref, cell.value)
        if cell.style is not None:
            sheet.set_cell_style_at(row - 1, cell.col - 1, cell.style)
