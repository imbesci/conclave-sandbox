from __future__ import annotations

from collections.abc import Callable
from typing import Any

import duke_sheets

from sandbox_mcp.office.audit.xlsx_parts import _audit_xlsx_xml_formulas
from sandbox_mcp.office.formulas.workbook_audit import _audit_workbook_formulas
from sandbox_mcp.office.operation_spec import OpSpec
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xlsx.cells import _calc_stats_dict, _duke_save_bytes
from sandbox_mcp.office.xlsx.operations.cells import append_rows, set_cell, set_cells
from sandbox_mcp.office.xlsx.operations.formatting import (
    clear_fill,
    freeze_panes,
    merge_cells,
    set_cell_style,
    set_column_width,
    set_range_style,
    set_row_height,
    unmerge_cells,
)
from sandbox_mcp.office.xlsx.operations.sheets import add_sheet, define_name, remove_sheet, rename_sheet
from sandbox_mcp.office.xlsx.operations.sorting import sort_rows
from sandbox_mcp.office.xlsx.provenance_sheet import _write_provenance_sheet
from sandbox_mcp.office.xlsx.saved_file_edits import apply_freezes_and_names
from sandbox_mcp.office.xlsx.workbook_edit import WorkbookEdit
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts

_WORKBOOK_OPERATIONS: dict[str, Callable[[WorkbookEdit, OpSpec], dict[str, Any]]] = {
    "set_cell": set_cell,
    "set_cells": set_cells,
    "append_rows": append_rows,
    "sort_rows": sort_rows,
    "clear_fill": clear_fill,
    "set_cell_style": set_cell_style,
    "set_range_style": set_range_style,
    "set_column_width": set_column_width,
    "set_row_height": set_row_height,
    "merge_cells": merge_cells,
    "unmerge_cells": unmerge_cells,
    "freeze_panes": freeze_panes,
    "add_sheet": add_sheet,
    "remove_sheet": remove_sheet,
    "rename_sheet": rename_sheet,
    "define_name": define_name,
}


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
    specs = [OpSpec(i, spec) for i, spec in enumerate(operations)]
    edit = WorkbookEdit(data)
    applied = [_apply_to_workbook(edit, spec) for spec in specs]
    if _audit_workbook_formulas(edit.workbook):
        raise ValueError("workbook contains disallowed formulas")
    if provenance is not None and update_provenance_sheet:
        _write_provenance_sheet(
            edit.workbook,
            title or "Workbook",
            provenance,
            prefer_existing_provenance=False,
            reserved_names=edit.sheet_names(),
        )
    saved, calculation = _calculate_and_save(edit)
    if _audit_xlsx_xml_formulas(_read_zip_parts(saved)):
        raise ValueError("workbook contains disallowed formulas")
    final_bytes = canonicalize_ooxml_zip(
        saved,
        title=title,
        provenance=provenance,
        template="mutated_xlsx",
        processor="extend-hq/duke-sheets",
        ensure_calc_on_load=True,
        preserve_from_original=data,
    )
    report: dict[str, Any] = {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "operations_applied": applied,
        "sheet_names": list(duke_sheets.Workbook.from_bytes(final_bytes).sheet_names),
        "calculation": calculation,
    }
    if edit.neutralized:
        report["neutralized_formulas"] = edit.neutralized
    return final_bytes, report


def _apply_to_workbook(edit: WorkbookEdit, spec: OpSpec) -> dict[str, Any]:
    name = str(spec.get("op") or "").strip().lower()
    if name == "update_cell":
        name = "set_cell"
    operation = _WORKBOOK_OPERATIONS.get(name)
    if operation is None:
        raise ValueError(
            f"unsupported Excel mutation op: {name}. Supported ops: {', '.join(_WORKBOOK_OPERATIONS)}"
        )
    return {"index": spec.index, "op": name, **operation(edit, spec)}


def _calculate_and_save(edit: WorkbookEdit) -> tuple[bytes, dict[str, Any]]:
    calculation = _calc_stats_dict(edit.workbook.calculate())
    saved = _duke_save_bytes(edit.workbook)
    if not (edit.final_names or edit.freezes):
        return saved, calculation
    saved = apply_freezes_and_names(edit, saved)
    if edit.final_names:
        renamed = duke_sheets.Workbook.from_bytes(saved)
        calculation = _calc_stats_dict(renamed.calculate())
        if not edit.freezes:
            saved = _duke_save_bytes(renamed)
    return saved, calculation
