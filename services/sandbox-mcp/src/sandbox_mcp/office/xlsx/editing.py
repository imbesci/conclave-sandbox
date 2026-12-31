from __future__ import annotations

from typing import Any

import duke_sheets

from sandbox_mcp.office.formulas.references import _parse_col_1based
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.xlsx.cell_operations import (
    _apply_append_rows,
    _apply_format_range,
    _apply_set_cell,
    _apply_set_cells,
    _OpSpec,
)
from sandbox_mcp.office.xlsx.cells import _calc_stats_dict, _duke_save_bytes, _resolve_duke_sheet
from sandbox_mcp.office.xlsx.layout_operations import (
    _apply_column_width,
    _apply_layout_operation,
    _apply_row_height,
    _sorted_rows,
)
from sandbox_mcp.office.xlsx.saving_edits import (
    _finish_edited_workbook,
    _open_workbook,
    _patch_saved_workbook,
    _recalculate_and_save,
)
from sandbox_mcp.office.xlsx.styles import _normalize_duke_style
from sandbox_mcp.office.xml_basics import col_letter
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds


def mutate_xlsx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
    update_provenance_sheet: bool = True,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate an existing Excel workbook via Extend-HQ DukeSheets with lexical + XML-level formula auditing
    (including defined names, conditional formatting & data validation), safe rename/remove/add_sheet handling,
    Purview/MIP label preservation, and live recalculation (C1, H3, H5, M4, N1, N4, N8, N10)."""
    validate_office_input_bounds(data)
    operations = [_OpSpec(i, spec) for i, spec in enumerate(operations)]
    wb, existing_safe_names = _open_workbook(data)

    rename_new_to_internal: dict[str, str] = {}
    internal_to_final: dict[str, str] = {}
    formula_rename_map: dict[str, str] = {}
    sheet_freezes: list[tuple[str, int, int]] = []
    neutralized_formulas: list[dict[str, str]] = []
    applied: list[dict[str, Any]] = []

    def _effective_sheet_names() -> list[str]:
        return [internal_to_final.get(s, s) for s in wb.sheet_names]

    def _resolve_logical_sheet(sheet_ref: str | int | None) -> duke_sheets.Worksheet:
        if sheet_ref is None or isinstance(sheet_ref, int):
            return _resolve_duke_sheet(wb, sheet_ref)
        s_name = str(sheet_ref)
        if s_name in rename_new_to_internal:
            internal = rename_new_to_internal[s_name]
            if internal in wb.sheet_names:
                return wb.get_sheet(internal)
        if s_name in wb.sheet_names and s_name not in internal_to_final:
            return wb.get_sheet(s_name)
        raise ValueError("requested worksheet not found")

    for idx, op_spec in enumerate(operations):
        op = str(op_spec.get("op") or "").strip().lower()
        if op in ("set_cell", "update_cell"):
            _apply_set_cell(
                existing_safe_names,
                internal_to_final,
                neutralized_formulas,
                applied,
                idx,
                op_spec,
                _resolve_logical_sheet,
            )
        elif op == "set_cells":
            _apply_set_cells(
                existing_safe_names,
                internal_to_final,
                neutralized_formulas,
                applied,
                idx,
                op_spec,
                op,
                _resolve_logical_sheet,
            )
        elif op == "append_rows":
            _apply_append_rows(
                existing_safe_names,
                internal_to_final,
                neutralized_formulas,
                applied,
                idx,
                op_spec,
                op,
                _resolve_logical_sheet,
            )
        elif op == "clear_fill":
            _apply_format_range(internal_to_final, applied, idx, op_spec, op, _resolve_logical_sheet)
        elif op == "sort_rows":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            start_row = int(op_spec["start_row"])
            end_row = int(op_spec["end_row"])
            if start_row < 1 or end_row < start_row:
                raise ValueError(f"invalid sort_rows row range: {start_row}..{end_row}")
            if end_row - start_row + 1 > 20_000:
                raise ValueError("sort_rows range exceeds 20,000 rows")
            col_raw = op_spec.get("sort_by_column", op_spec.get("column", op_spec.get("col")))
            sort_col_1 = _parse_col_1based(col_raw)
            order_raw = str(op_spec.get("order") or "asc").strip().lower()
            if order_raw in ("asc", "ascending"):
                descending = False
            elif order_raw in ("desc", "descending"):
                descending = True
            else:
                raise ValueError(f"invalid sort_rows order: {order_raw!r} (use 'asc' or 'desc')")
            ur = ws.used_range
            if ur is None:
                applied.append(
                    {
                        "index": idx,
                        "op": op,
                        "sheet": internal_to_final.get(ws.name, ws.name),
                        "rows_sorted": 0,
                    }
                )
                continue
            sorted_rows = _sorted_rows(
                wb,
                existing_safe_names,
                neutralized_formulas,
                op_spec,
                ws,
                ur,
                start_row,
                end_row,
                sort_col_1,
                descending,
            )
            applied.append(
                {
                    "index": idx,
                    "op": op,
                    "sheet": internal_to_final.get(ws.name, ws.name),
                    "start_row": start_row,
                    "end_row": end_row,
                    "sort_by_column": col_letter(sort_col_1),
                    "order": "desc" if descending else "asc",
                    "rows_sorted": len(sorted_rows),
                }
            )
        elif op == "set_cell_style":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            cell = str(op_spec["cell"]).strip().upper()
            ws.set_cell_style(cell, _normalize_duke_style(op_spec["style"]))
            applied.append(
                {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "cell": cell}
            )
        elif op == "set_range_style":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            rng = str(op_spec["range"]).strip().upper()
            ws.set_range_style(rng, _normalize_duke_style(op_spec["style"]))
            applied.append(
                {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng}
            )
        elif op == "set_column_width":
            _apply_column_width(internal_to_final, applied, idx, op_spec, op, _resolve_logical_sheet)
        elif op == "set_row_height":
            _apply_row_height(internal_to_final, applied, idx, op_spec, op, _resolve_logical_sheet)
        else:
            sheet_freezes = _apply_layout_operation(
                wb,
                existing_safe_names,
                rename_new_to_internal,
                internal_to_final,
                formula_rename_map,
                sheet_freezes,
                applied,
                idx,
                op_spec,
                op,
                _resolve_logical_sheet,
                _effective_sheet_names,
            )

    calc_stats, raw_bytes = _recalculate_and_save(
        provenance, title, update_provenance_sheet, wb, _effective_sheet_names
    )

    if internal_to_final or sheet_freezes:
        raw_bytes = _patch_saved_workbook(internal_to_final, formula_rename_map, sheet_freezes, raw_bytes)

        if internal_to_final:
            recalc_wb = duke_sheets.Workbook.from_bytes(raw_bytes)
            calc_stats = _calc_stats_dict(recalc_wb.calculate())
            if not sheet_freezes:
                raw_bytes = _duke_save_bytes(recalc_wb)

    return _finish_edited_workbook(
        data, provenance, title, neutralized_formulas, applied, calc_stats, raw_bytes
    )
