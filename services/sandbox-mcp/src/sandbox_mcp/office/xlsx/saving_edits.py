from __future__ import annotations

import posixpath
from typing import Any

import duke_sheets
from lxml import etree as LET

from sandbox_mcp.office.audit.xlsx_parts import _audit_xlsx_xml_formulas
from sandbox_mcp.office.formulas.references import _rewrite_sheet_refs_in_formula
from sandbox_mcp.office.formulas.safety import is_safe_excel_formula
from sandbox_mcp.office.formulas.workbook_audit import _audit_workbook_formulas
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xlsx.cells import _calc_stats_dict, _duke_save_bytes, _extract_named_range_defs
from sandbox_mcp.office.xlsx.provenance_sheet import _write_provenance_sheet
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, col_letter
from sandbox_mcp.office.xml_names import _NS_C, _NS_OREL, _NS_REL, _NS_S
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts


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
