from __future__ import annotations

import posixpath

from lxml import etree as LET

from sandbox_mcp.office.formulas.references import _rewrite_sheet_refs_in_formula
from sandbox_mcp.office.xlsx.workbook_edit import WorkbookEdit
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, col_letter
from sandbox_mcp.office.xml_names import _NS_C, _NS_OREL, _NS_REL, _NS_S
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts

_WORKBOOK = "xl/workbook.xml"
_WORKBOOK_RELS = "xl/_rels/workbook.xml.rels"
_SHEET_FORMULAS = (
    f".//{{{_NS_S}}}f",
    f".//{{{_NS_S}}}cfRule/{{{_NS_S}}}formula",
    f".//{{{_NS_S}}}dataValidation/{{{_NS_S}}}formula1",
    f".//{{{_NS_S}}}dataValidation/{{{_NS_S}}}formula2",
)
_CHART_FORMULAS = (f".//{{{_NS_C}}}f",)


def apply_freezes_and_names(edit: WorkbookEdit, saved: bytes) -> bytes:
    """Write the frozen panes and the final sheet names into the saved file, which the library can't do itself."""
    parts = _read_zip_parts(saved)
    workbook = _parse_xml(parts[_WORKBOOK])
    if edit.freezes and _WORKBOOK_RELS in parts:
        _freeze_sheets(parts, workbook, edit.freezes)
    if edit.final_names:
        for sheet in workbook.findall(f".//{{{_NS_S}}}sheet"):
            if sheet.get("name") in edit.final_names:
                sheet.set("name", edit.final_names[sheet.get("name")])
        if edit.renamed_in_formulas:
            _rename_in_formulas(parts, workbook, edit.renamed_in_formulas)
        parts[_WORKBOOK] = _to_xml_bytes(workbook)
    return _write_zip_parts(parts)


def _freeze_sheets(
    parts: dict[str, bytes], workbook: LET._Element, freezes: list[tuple[str, int, int]]
) -> None:
    sheet_parts = _sheet_parts(parts, workbook)
    for name, row, col in freezes:
        part = sheet_parts.get(name)
        if not part or part not in parts:
            continue
        sheet = _parse_xml(parts[part])
        view = _sheet_view(sheet)
        old_pane = view.find(f"{{{_NS_S}}}pane")
        if old_pane is not None:
            view.remove(old_pane)
        view.insert(0, _frozen_pane(row, col))
        parts[part] = _to_xml_bytes(sheet)


def _sheet_parts(parts: dict[str, bytes], workbook: LET._Element) -> dict[str, str]:
    """The file that holds each sheet, by sheet name."""
    targets = {
        rel.get("Id", ""): rel.get("Target", "")
        for rel in _parse_xml(parts[_WORKBOOK_RELS]).findall(f"{{{_NS_REL}}}Relationship")
    }
    found: dict[str, str] = {}
    for sheet in workbook.findall(f".//{{{_NS_S}}}sheet"):
        rel_id, name = sheet.get(f"{{{_NS_OREL}}}id"), sheet.get("name")
        if rel_id and name and rel_id in targets:
            found[name] = posixpath.normpath(posixpath.join("xl", targets[rel_id]))
    return found


def _sheet_view(sheet: LET._Element) -> LET._Element:
    views = sheet.find(f"{{{_NS_S}}}sheetViews")
    if views is None:
        views = LET.Element(f"{{{_NS_S}}}sheetViews")
        come_first = (f"{{{_NS_S}}}sheetPr", f"{{{_NS_S}}}dimension")
        sheet.insert(
            max((i + 1 for i, child in enumerate(sheet) if child.tag in come_first), default=0), views
        )
    view = views.find(f"{{{_NS_S}}}sheetView")
    if view is None:
        view = LET.SubElement(views, f"{{{_NS_S}}}sheetView", {"workbookViewId": "0"})
    return view


def _frozen_pane(row: int, col: int) -> LET._Element:
    pane = {"topLeftCell": f"{col_letter(col + 1)}{row + 1}", "state": "frozen"}
    if col > 0:
        pane["xSplit"] = str(col)
    if row > 0:
        pane["ySplit"] = str(row)
    if row > 0 or col > 0:
        pane["activePane"] = "topRight" if row <= 0 else "bottomRight" if col > 0 else "bottomLeft"
    return LET.Element(f"{{{_NS_S}}}pane", pane)


def _rename_in_formulas(parts: dict[str, bytes], workbook: LET._Element, renamed: dict[str, str]) -> None:
    for defined in workbook.findall(f".//{{{_NS_S}}}definedName"):
        if defined.text:
            defined.text = _rewrite_sheet_refs_in_formula(defined.text, renamed)
    for name in list(parts):
        if not name.endswith(".xml"):
            continue
        if name.startswith("xl/worksheets/sheet"):
            _rename_in_part(parts, name, _SHEET_FORMULAS, renamed)
        elif name.startswith("xl/charts/chart"):
            _rename_in_part(parts, name, _CHART_FORMULAS, renamed)


def _rename_in_part(
    parts: dict[str, bytes], name: str, formula_paths: tuple[str, ...], renamed: dict[str, str]
) -> None:
    root = _parse_xml(parts[name])
    changed = False
    for path in formula_paths:
        for formula in root.findall(path):
            if not formula.text:
                continue
            rewritten = _rewrite_sheet_refs_in_formula(formula.text, renamed)
            if rewritten != formula.text:
                formula.text = rewritten
                changed = True
    if changed:
        parts[name] = _to_xml_bytes(root)
