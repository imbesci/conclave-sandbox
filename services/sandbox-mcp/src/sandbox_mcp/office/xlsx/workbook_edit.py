from __future__ import annotations

from typing import Any

import duke_sheets

from sandbox_mcp.office.audit.xlsx_parts import _audit_xlsx_xml_formulas
from sandbox_mcp.office.formulas.safety import is_safe_excel_formula
from sandbox_mcp.office.operation_spec import OpSpec
from sandbox_mcp.office.xlsx.cells import _extract_named_range_defs, _resolve_duke_sheet, _set_guarded_cell
from sandbox_mcp.office.zip_files.parts import _read_zip_parts

NEW_SHEET_PREFIX = "__conclave_new_"


class WorkbookEdit:
    """A workbook being edited. Renames and freezes are kept aside, and written into the saved file at the end."""

    def __init__(self, data: bytes) -> None:
        if data[:4] == b"PK\x03\x04" and _audit_xlsx_xml_formulas(_read_zip_parts(data)):
            raise ValueError("workbook contains disallowed formulas")
        self.workbook = duke_sheets.Workbook.from_bytes(data)
        self.defined_names = _safe_defined_names(self.workbook)
        self.final_names: dict[str, str] = {}
        self.internal_names: dict[str, str] = {}
        self.renamed_in_formulas: dict[str, str] = {}
        self.freezes: list[tuple[str, int, int]] = []
        self.neutralized: list[dict[str, str]] = []

    def sheet_names(self) -> list[str]:
        return [self.final_names.get(name, name) for name in self.workbook.sheet_names]

    def name_of(self, sheet: duke_sheets.Worksheet) -> str:
        return self.final_names.get(sheet.name, sheet.name)

    def find_sheet(self, wanted: str | int | None) -> duke_sheets.Worksheet:
        if wanted is None or isinstance(wanted, int):
            return _resolve_duke_sheet(self.workbook, wanted)
        name = str(wanted)
        existing = self.workbook.sheet_names
        if self.internal_names.get(name) in existing:
            return self.workbook.get_sheet(self.internal_names[name])
        if name in existing and name not in self.final_names:
            return self.workbook.get_sheet(name)
        raise ValueError("requested worksheet not found")

    def sheet_for(self, op: OpSpec) -> duke_sheets.Worksheet:
        return self.find_sheet(op.get("sheet"))

    def write_cell(self, sheet: duke_sheets.Worksheet, cell: str, value: Any, *, allow_formula: bool) -> bool:
        return _set_guarded_cell(
            sheet,
            cell,
            value,
            allow_formula=allow_formula,
            allowed_names=self.defined_names,
            neutralized=self.neutralized,
        )


def _safe_defined_names(workbook: duke_sheets.Workbook) -> set[str]:
    names: set[str] = set()
    for name, refers_to in _extract_named_range_defs(workbook):
        if not is_safe_excel_formula(
            refers_to, allowed_names=None, require_leading_equals=False, allow_multi_area=True
        ):
            raise ValueError("workbook contains disallowed formulas")
        names.add(name)
    return names
