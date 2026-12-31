from __future__ import annotations

import re
from typing import Any

from sandbox_mcp.office.formulas.references import _parse_col_1based, _shift_formula_row_refs
from sandbox_mcp.office.formulas.safety import is_safe_excel_formula
from sandbox_mcp.office.xlsx.cells import _set_guarded_cell, _validate_sheet_name
from sandbox_mcp.office.xml_basics import col_letter, strip_xml_ctrl


def _sorted_rows(
    wb,
    existing_safe_names: set[str],
    neutralized_formulas: list[dict[str, str]],
    op_spec,
    ws,
    ur,
    start_row,
    end_row,
    sort_col_1,
    descending,
):
    start_col_1 = _parse_col_1based(op_spec["start_col"]) if op_spec.get("start_col") is not None else 1
    end_col_1 = (
        _parse_col_1based(op_spec["end_col"])
        if op_spec.get("end_col") is not None
        else max(ur[3] + 1, sort_col_1)
    )
    if end_col_1 < start_col_1 or not (start_col_1 <= sort_col_1 <= end_col_1):
        raise ValueError("sort_by_column must lie within [start_col, end_col]")
    for mr in ws.merged_regions:
        if mr.end_row >= start_row - 1 and mr.start_row <= end_row - 1:
            raise ValueError(f"cannot sort rows overlapping merged region {mr.range}")
    if any(ws.get_formula_at(r - 1, sort_col_1 - 1) is not None for r in range(start_row, end_row + 1)):
        wb.calculate()
    captured_rows: list[tuple[int, Any, list[tuple[int, str | None, Any, Any]]]] = []
    for r in range(start_row, end_row + 1):
        cells_in_row: list[tuple[int, str | None, Any, Any]] = []
        sort_val: Any = None
        for c1 in range(start_col_1, end_col_1 + 1):
            f_str = ws.get_formula_at(r - 1, c1 - 1)
            raw_v = ws.get_cell_at(r - 1, c1 - 1).to_python()
            st_obj = ws.get_cell_style_at(r - 1, c1 - 1)
            if c1 == sort_col_1:
                sort_val = (
                    ws.get_calculated_value_at(r - 1, c1 - 1).to_python() if f_str is not None else raw_v
                )
            cells_in_row.append((c1, f_str, raw_v, st_obj))
        captured_rows.append((r, sort_val, cells_in_row))

    def _is_empty_sort(v: Any) -> bool:
        return v is None or (isinstance(v, str) and v.strip() == "")

    def _sort_key(item: tuple[int, Any, list[Any]]) -> tuple[int, float, str]:
        v = item[1]
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return (0, float(v), "")
        return (1, 0.0, str(v).casefold())

    non_empty = [row for row in captured_rows if not _is_empty_sort(row[1])]
    empty = [row for row in captured_rows if _is_empty_sort(row[1])]
    non_empty.sort(key=_sort_key, reverse=descending)
    sorted_rows = non_empty + empty

    for target_r, (old_r, _sv, cells_in_row) in zip(range(start_row, end_row + 1), sorted_rows, strict=True):
        for c1, f_str, raw_v, st_obj in cells_in_row:
            ref = f"{col_letter(c1)}{target_r}"
            if f_str is not None:
                shifted = _shift_formula_row_refs(f_str, old_r, target_r)
                _set_guarded_cell(
                    ws,
                    ref,
                    shifted,
                    allow_formula=True,
                    allowed_names=existing_safe_names,
                    neutralized=neutralized_formulas,
                )
            else:
                ws.set_cell(ref, raw_v)
            if st_obj is not None:
                ws.set_cell_style_at(target_r - 1, c1 - 1, st_obj)
    return sorted_rows


def _apply_layout_operation(
    wb,
    existing_safe_names: set[str],
    rename_new_to_internal: dict[str, str],
    internal_to_final: dict[str, str],
    formula_rename_map: dict[str, str],
    sheet_freezes: list[tuple[str, int, int]],
    applied: list[dict[str, Any]],
    idx,
    op_spec,
    op,
    _resolve_logical_sheet,
    _effective_sheet_names,
) -> list[tuple[str, int, int]]:
    if op == "merge_cells":
        ws = _resolve_logical_sheet(op_spec.get("sheet"))
        ws.merge_cells(str(op_spec["range"]).strip().upper())
        applied.append(
            {
                "index": idx,
                "op": op,
                "sheet": internal_to_final.get(ws.name, ws.name),
                "range": op_spec["range"],
            }
        )
    elif op == "unmerge_cells":
        ws = _resolve_logical_sheet(op_spec.get("sheet"))
        ws.unmerge_cells(str(op_spec["range"]).strip().upper())
        applied.append(
            {
                "index": idx,
                "op": op,
                "sheet": internal_to_final.get(ws.name, ws.name),
                "range": op_spec["range"],
            }
        )
    elif op == "freeze_panes":
        ws = _resolve_logical_sheet(op_spec.get("sheet"))
        f_row = max(0, int(op_spec.get("row", 1)))
        f_col = max(0, int(op_spec.get("col", 0)))
        sheet_freezes.append((ws.name, f_row, f_col))
        applied.append(
            {
                "index": idx,
                "op": op,
                "sheet": internal_to_final.get(ws.name, ws.name),
                "row": f_row,
                "col": f_col,
            }
        )
    elif op == "add_sheet":
        name = _validate_sheet_name(str(op_spec["name"]), _effective_sheet_names())
        existing_internal_lower = {s.lower() for s in wb.sheet_names}
        if name.lower() in existing_internal_lower:
            tmp_n = f"__conclave_new_{idx}"
            while tmp_n.lower() in existing_internal_lower:
                tmp_n += "_"
            wb.add_sheet(tmp_n)
            internal_to_final[tmp_n] = name
            rename_new_to_internal[name] = tmp_n
        else:
            wb.add_sheet(name)
        applied.append({"index": idx, "op": op, "name": name})
    elif op == "remove_sheet":
        if len(wb.sheet_names) <= 1:
            raise ValueError("cannot remove the last remaining worksheet")
        ws = _resolve_logical_sheet(op_spec["sheet"])
        internal_name = ws.name
        logical_name = internal_to_final.get(internal_name, internal_name)
        s_idx = wb.sheet_index(internal_name)
        if s_idx is None:
            raise ValueError("requested worksheet not found")
        wb.remove_sheet(s_idx)
        internal_to_final.pop(internal_name, None)
        formula_rename_map.pop(internal_name, None)
        for k in [k for k, v in rename_new_to_internal.items() if v == internal_name]:
            rename_new_to_internal.pop(k, None)
        sheet_freezes = [(sn, fr, fc) for sn, fr, fc in sheet_freezes if sn != internal_name]
        applied.append({"index": idx, "op": op, "sheet": logical_name})
    elif op == "rename_sheet":
        old_ws = _resolve_logical_sheet(op_spec["sheet"])
        internal_name = old_ws.name
        cur_logical = internal_to_final.get(internal_name, internal_name)
        new_name = _validate_sheet_name(
            str(op_spec["new_name"]), _effective_sheet_names(), ignore_existing=cur_logical
        )
        rename_new_to_internal.pop(cur_logical, None)
        internal_to_final[internal_name] = new_name
        rename_new_to_internal[new_name] = internal_name
        if not internal_name.startswith("__conclave_new_"):
            formula_rename_map[internal_name] = new_name
        applied.append({"index": idx, "op": op, "from": cur_logical, "to": new_name})
    elif op == "define_name":
        nr_name = strip_xml_ctrl(str(op_spec["name"])).strip()
        refers_to = strip_xml_ctrl(str(op_spec["refers_to"])).strip()
        if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]{0,127}", nr_name):
            raise ValueError("invalid defined name")
        if not is_safe_excel_formula(
            refers_to, allowed_names=None, require_leading_equals=False, allow_multi_area=True
        ):
            raise ValueError("disallowed formula expression in define_name")
        wb.define_name(nr_name, refers_to)
        existing_safe_names.add(nr_name)
        applied.append({"index": idx, "op": op, "name": nr_name})
    else:
        raise ValueError(
            f"unsupported Excel mutation op: {op}. Supported ops: "
            "set_cell, set_cells, append_rows, sort_rows, clear_fill, "
            "set_cell_style, set_range_style, set_column_width, set_row_height, "
            "merge_cells, unmerge_cells, freeze_panes, add_sheet, remove_sheet, rename_sheet, define_name"
        )
    return sheet_freezes


def _apply_column_width(
    internal_to_final: dict[str, str], applied: list[dict[str, Any]], idx, op_spec, op, _resolve_logical_sheet
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    col = int(op_spec["col"])
    width = float(op_spec["width"])
    ws.set_column_width(col, width)
    applied.append(
        {
            "index": idx,
            "op": op,
            "sheet": internal_to_final.get(ws.name, ws.name),
            "col": col,
            "width": width,
        }
    )


def _apply_row_height(
    internal_to_final: dict[str, str], applied: list[dict[str, Any]], idx, op_spec, op, _resolve_logical_sheet
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    row = int(op_spec["row"])
    height = float(op_spec["height"])
    ws.set_row_height(row, height)
    applied.append(
        {
            "index": idx,
            "op": op,
            "sheet": internal_to_final.get(ws.name, ws.name),
            "row": row,
            "height": height,
        }
    )
