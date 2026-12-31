from __future__ import annotations

import re
from typing import Any

from sandbox_mcp.office.formulas.safety import is_safe_excel_formula
from sandbox_mcp.office.operation_spec import OpSpec
from sandbox_mcp.office.xlsx.cells import _validate_sheet_name
from sandbox_mcp.office.xlsx.workbook_edit import NEW_SHEET_PREFIX, WorkbookEdit
from sandbox_mcp.office.xml_basics import strip_xml_ctrl


def add_sheet(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    """Add a sheet, under a stand-in name while a renamed sheet still holds the wanted one."""
    name = _validate_sheet_name(str(op["name"]), edit.sheet_names())
    taken = {existing.lower() for existing in edit.workbook.sheet_names}
    if name.lower() not in taken:
        edit.workbook.add_sheet(name)
        return {"name": name}
    stand_in = f"{NEW_SHEET_PREFIX}{op.index}"
    while stand_in.lower() in taken:
        stand_in += "_"
    edit.workbook.add_sheet(stand_in)
    edit.final_names[stand_in] = name
    edit.internal_names[name] = stand_in
    return {"name": name}


def remove_sheet(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    if len(edit.workbook.sheet_names) <= 1:
        raise ValueError("cannot remove the last remaining worksheet")
    sheet = edit.find_sheet(op["sheet"])
    internal, shown = sheet.name, edit.name_of(sheet)
    position = edit.workbook.sheet_index(internal)
    if position is None:
        raise ValueError("requested worksheet not found")
    edit.workbook.remove_sheet(position)
    edit.final_names.pop(internal, None)
    edit.renamed_in_formulas.pop(internal, None)
    edit.internal_names = {name: held for name, held in edit.internal_names.items() if held != internal}
    edit.freezes = [freeze for freeze in edit.freezes if freeze[0] != internal]
    return {"sheet": shown}


def rename_sheet(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    sheet = edit.find_sheet(op["sheet"])
    internal, old_name = sheet.name, edit.name_of(sheet)
    new_name = _validate_sheet_name(str(op["new_name"]), edit.sheet_names(), ignore_existing=old_name)
    edit.internal_names.pop(old_name, None)
    edit.final_names[internal] = new_name
    edit.internal_names[new_name] = internal
    if not internal.startswith(NEW_SHEET_PREFIX):
        edit.renamed_in_formulas[internal] = new_name
    return {"from": old_name, "to": new_name}


def define_name(edit: WorkbookEdit, op: OpSpec) -> dict[str, Any]:
    name = strip_xml_ctrl(str(op["name"])).strip()
    refers_to = strip_xml_ctrl(str(op["refers_to"])).strip()
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]{0,127}", name):
        raise ValueError("invalid defined name")
    if not is_safe_excel_formula(
        refers_to, allowed_names=None, require_leading_equals=False, allow_multi_area=True
    ):
        raise ValueError("disallowed formula expression in define_name")
    edit.workbook.define_name(name, refers_to)
    edit.defined_names.add(name)
    return {"name": name}
