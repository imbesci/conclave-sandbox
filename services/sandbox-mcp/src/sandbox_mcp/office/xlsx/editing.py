from __future__ import annotations

import posixpath
import re
from typing import Any

import duke_sheets
from lxml import etree as LET

from sandbox_mcp.office.audit.xlsx_parts import _audit_xlsx_xml_formulas
from sandbox_mcp.office.formulas.references import (
    _parse_col_1based,
    _rewrite_sheet_refs_in_formula,
    _shift_formula_row_refs,
)
from sandbox_mcp.office.formulas.safety import is_safe_excel_formula
from sandbox_mcp.office.formulas.workbook_audit import _audit_workbook_formulas
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xlsx.cells import (
    _calc_stats_dict,
    _duke_save_bytes,
    _extract_named_range_defs,
    _resolve_duke_sheet,
    _set_guarded_cell,
    _validate_sheet_name,
)
from sandbox_mcp.office.xlsx.provenance_sheet import _write_provenance_sheet
from sandbox_mcp.office.xlsx.styles import _normalize_duke_style
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, col_letter, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_C, _NS_OREL, _NS_REL, _NS_S
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts


class _OpSpec(dict):
    """One operation, which names itself and the field when a required one is missing."""

    def __init__(self, index: int, spec: Any) -> None:
        if not isinstance(spec, dict):
            raise ValueError(f"operation {index} must be an object with an `op`, not {type(spec).__name__}")
        super().__init__(spec)
        self.index = index

    def __missing__(self, key: str) -> Any:
        given = ", ".join(sorted(str(k) for k in self if k != "op"))[:200] or "none"
        raise ValueError(
            f"operation {self.index} ({self.get('op')}) is missing `{key}`; fields given: {given}"
        )


def _apply_set_cell(
    existing_safe_names: set[str],
    internal_to_final: dict[str, str],
    neutralized_formulas: list[dict[str, str]],
    applied: list[dict[str, Any]],
    idx,
    op_spec,
    _resolve_logical_sheet,
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    cell = str(op_spec["cell"]).strip().upper()
    allow_f = bool(op_spec.get("allow_formula", True))
    wrote_f = _set_guarded_cell(
        ws,
        cell,
        op_spec.get("value"),
        allow_formula=allow_f,
        allowed_names=existing_safe_names,
        neutralized=neutralized_formulas,
    )
    if op_spec.get("style"):
        ws.set_cell_style(cell, _normalize_duke_style(op_spec["style"]))
    applied.append(
        {
            "index": idx,
            "op": "set_cell",
            "sheet": internal_to_final.get(ws.name, ws.name),
            "cell": cell,
            "formula": wrote_f,
        }
    )


def _apply_set_cells(
    existing_safe_names: set[str],
    internal_to_final: dict[str, str],
    neutralized_formulas: list[dict[str, str]],
    applied: list[dict[str, Any]],
    idx,
    op_spec,
    op,
    _resolve_logical_sheet,
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    cells = op_spec.get("cells") or {}
    allow_f = bool(op_spec.get("allow_formula", True))
    before_n = len(neutralized_formulas)
    for cell_ref, val in cells.items():
        _set_guarded_cell(
            ws,
            str(cell_ref).strip().upper(),
            val,
            allow_formula=allow_f,
            allowed_names=existing_safe_names,
            neutralized=neutralized_formulas,
        )
    applied.append(
        {
            "index": idx,
            "op": op,
            "sheet": internal_to_final.get(ws.name, ws.name),
            "count": len(cells),
            "neutralized": len(neutralized_formulas) - before_n,
        }
    )


def _apply_append_rows(
    existing_safe_names: set[str],
    internal_to_final: dict[str, str],
    neutralized_formulas: list[dict[str, str]],
    applied: list[dict[str, Any]],
    idx,
    op_spec,
    op,
    _resolve_logical_sheet,
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    rows = op_spec.get("rows") or []
    allow_f = bool(op_spec.get("allow_formulas", True))
    start_col = int(op_spec.get("start_col", 1))
    ur = ws.used_range
    next_row = (ur[2] + 2) if ur is not None else 1
    before_n = len(neutralized_formulas)
    for r_off, row_vals in enumerate(rows):
        for c_off, val in enumerate(row_vals):
            ref = f"{col_letter(start_col + c_off)}{next_row + r_off}"
            _set_guarded_cell(
                ws,
                ref,
                val,
                allow_formula=allow_f and c_off > 0,
                allowed_names=existing_safe_names,
                neutralized=neutralized_formulas,
            )
    applied.append(
        {
            "index": idx,
            "op": op,
            "sheet": internal_to_final.get(ws.name, ws.name),
            "rows_added": len(rows),
            "start_row": next_row,
            "neutralized": len(neutralized_formulas) - before_n,
        }
    )


def _apply_format_range(
    internal_to_final: dict[str, str], applied: list[dict[str, Any]], idx, op_spec, op, _resolve_logical_sheet
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    if op_spec.get("range"):
        rng = str(op_spec["range"]).strip().upper()
        ws.set_range_style(rng, {"fill": {"fill_type": "none"}})
        applied.append(
            {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng}
        )
    elif op_spec.get("cell"):
        cell = str(op_spec["cell"]).strip().upper()
        ws.set_cell_style(cell, {"fill": {"fill_type": "none"}})
        applied.append(
            {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "cell": cell}
        )
    else:
        ur = ws.used_range
        if ur is not None:
            rng = f"{col_letter(ur[1] + 1)}{ur[0] + 1}:{col_letter(ur[3] + 1)}{ur[2] + 1}"
            ws.set_range_style(rng, {"fill": {"fill_type": "none"}})
        else:
            rng = ""
        applied.append(
            {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng}
        )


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


def _patch_saved_workbook(
    internal_to_final: dict[str, str],
    formula_rename_map: dict[str, str],
    sheet_freezes: list[tuple[str, int, int]],
    raw_bytes,
):
    parts = _read_zip_parts(raw_bytes)
    wb_root = _parse_xml(parts["xl/workbook.xml"])
    if sheet_freezes and "xl/_rels/workbook.xml.rels" in parts:
        wb_rels = _parse_xml(parts["xl/_rels/workbook.xml.rels"])
        rid_to_target = {
            rel.get("Id", ""): rel.get("Target", "") for rel in wb_rels.findall(f"{{{_NS_REL}}}Relationship")
        }
        name_to_part: dict[str, str] = {}
        for sh in wb_root.findall(f".//{{{_NS_S}}}sheet"):
            rid = sh.get(f"{{{_NS_OREL}}}id")
            sname_attr = sh.get("name")
            if rid and sname_attr and rid in rid_to_target:
                name_to_part[sname_attr] = posixpath.normpath(posixpath.join("xl", rid_to_target[rid]))
        for internal_name, f_row, f_col in sheet_freezes:
            spart = name_to_part.get(internal_name)
            if not spart or spart not in parts:
                continue
            ws_root = _parse_xml(parts[spart])
            svs = ws_root.find(f"{{{_NS_S}}}sheetViews")
            if svs is None:
                svs = LET.Element(f"{{{_NS_S}}}sheetViews")
                ins_at = 0
                for idx_c, ch in enumerate(ws_root):
                    if ch.tag in (f"{{{_NS_S}}}sheetPr", f"{{{_NS_S}}}dimension"):
                        ins_at = idx_c + 1
                ws_root.insert(ins_at, svs)
            sv = svs.find(f"{{{_NS_S}}}sheetView")
            if sv is None:
                sv = LET.SubElement(svs, f"{{{_NS_S}}}sheetView", {"workbookViewId": "0"})
            old_pane = sv.find(f"{{{_NS_S}}}pane")
            if old_pane is not None:
                sv.remove(old_pane)
            pane_attrib = {
                "topLeftCell": f"{col_letter(f_col + 1)}{f_row + 1}",
                "state": "frozen",
            }
            if f_col > 0:
                pane_attrib["xSplit"] = str(f_col)
            if f_row > 0:
                pane_attrib["ySplit"] = str(f_row)
            if f_row > 0 and f_col > 0:
                pane_attrib["activePane"] = "bottomRight"
            elif f_row > 0:
                pane_attrib["activePane"] = "bottomLeft"
            elif f_col > 0:
                pane_attrib["activePane"] = "topRight"
            sv.insert(0, LET.Element(f"{{{_NS_S}}}pane", pane_attrib))
            parts[spart] = _to_xml_bytes(ws_root)

    if internal_to_final:
        for sh in wb_root.findall(f".//{{{_NS_S}}}sheet"):
            cur_n = sh.get("name")
            if cur_n in internal_to_final:
                sh.set("name", internal_to_final[cur_n])
        if formula_rename_map:
            for dn in wb_root.findall(f".//{{{_NS_S}}}definedName"):
                if dn.text:
                    dn.text = _rewrite_sheet_refs_in_formula(dn.text, formula_rename_map)
            for pname in list(parts.keys()):
                if pname.startswith("xl/worksheets/sheet") and pname.endswith(".xml"):
                    s_root = _parse_xml(parts[pname])
                    s_changed = False
                    for tag_q in (
                        f".//{{{_NS_S}}}f",
                        f".//{{{_NS_S}}}cfRule/{{{_NS_S}}}formula",
                        f".//{{{_NS_S}}}dataValidation/{{{_NS_S}}}formula1",
                        f".//{{{_NS_S}}}dataValidation/{{{_NS_S}}}formula2",
                    ):
                        for f_el in s_root.findall(tag_q):
                            if f_el.text:
                                new_f = _rewrite_sheet_refs_in_formula(f_el.text, formula_rename_map)
                                if new_f != f_el.text:
                                    f_el.text = new_f
                                    s_changed = True
                    if s_changed:
                        parts[pname] = _to_xml_bytes(s_root)
                elif pname.startswith("xl/charts/chart") and pname.endswith(".xml"):
                    c_root = _parse_xml(parts[pname])
                    c_changed = False
                    for f_el in c_root.findall(f".//{{{_NS_C}}}f"):
                        if f_el.text:
                            new_f = _rewrite_sheet_refs_in_formula(f_el.text, formula_rename_map)
                            if new_f != f_el.text:
                                f_el.text = new_f
                                c_changed = True
                    if c_changed:
                        parts[pname] = _to_xml_bytes(c_root)
        parts["xl/workbook.xml"] = _to_xml_bytes(wb_root)
    raw_bytes = _write_zip_parts(parts)
    return raw_bytes


def _finish_edited_workbook(
    data: bytes,
    provenance: DeliverableProvenance | None,
    title: str | None,
    neutralized_formulas: list[dict[str, str]],
    applied: list[dict[str, Any]],
    calc_stats,
    raw_bytes,
) -> tuple[bytes, dict[str, Any]]:
    if _audit_xlsx_xml_formulas(_read_zip_parts(raw_bytes)):
        raise ValueError("workbook contains disallowed formulas")

    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template="mutated_xlsx",
        processor="extend-hq/duke-sheets",
        ensure_calc_on_load=True,
        preserve_from_original=data,
    )
    verify_wb = duke_sheets.Workbook.from_bytes(final_bytes)
    meta_out: dict[str, Any] = {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "operations_applied": applied,
        "sheet_names": list(verify_wb.sheet_names),
        "calculation": calc_stats,
    }
    if neutralized_formulas:
        meta_out["neutralized_formulas"] = neutralized_formulas
    return final_bytes, meta_out


def _open_workbook(data: bytes):
    if data[:4] == b"PK\x03\x04":
        input_parts = _read_zip_parts(data)
        if _audit_xlsx_xml_formulas(input_parts):
            raise ValueError("workbook contains disallowed formulas")

    wb = duke_sheets.Workbook.from_bytes(data)

    existing_safe_names: set[str] = set()
    for nr_name, refers_to in _extract_named_range_defs(wb):
        if is_safe_excel_formula(
            refers_to, allowed_names=None, require_leading_equals=False, allow_multi_area=True
        ):
            existing_safe_names.add(nr_name)
        else:
            raise ValueError("workbook contains disallowed formulas")
    return wb, existing_safe_names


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


def _recalculate_and_save(
    provenance: DeliverableProvenance | None,
    title: str | None,
    update_provenance_sheet: bool,
    wb,
    _effective_sheet_names,
):
    violations = _audit_workbook_formulas(wb)
    if violations:
        raise ValueError("workbook contains disallowed formulas")

    if provenance is not None and update_provenance_sheet:
        _write_provenance_sheet(
            wb,
            title or "Workbook",
            provenance,
            prefer_existing_provenance=False,
            reserved_names=_effective_sheet_names(),
        )

    calc_stats = _calc_stats_dict(wb.calculate())
    raw_bytes = _duke_save_bytes(wb)
    return calc_stats, raw_bytes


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
