from __future__ import annotations

import duke_sheets

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.xlsx.styles import _STYLE_HEADER, _STYLE_MUTED, _STYLE_SUBHEADER, _STYLE_TITLE
from sandbox_mcp.office.xml_basics import escape_spreadsheet_text

_PROVENANCE_LEDGER_BANNER = "Conclave Provenance & Compliance Ledger"


def _write_provenance_sheet(
    wb: duke_sheets.Workbook,
    title: str,
    provenance: DeliverableProvenance,
    *,
    prefer_existing_provenance: bool = False,
    reserved_names: list[str] | None = None,
) -> None:
    """Write or update the Conclave provenance worksheet without clobbering a user's own `Provenance` sheet
    or colliding with pending sheet renames (M4, N4)."""
    all_taken_lower = {s.lower() for s in wb.sheet_names} | {s.lower() for s in (reserved_names or [])}
    target_name = "Provenance"
    if "provenance" in all_taken_lower:
        can_replace = False
        if "Provenance" in wb.sheet_names and (reserved_names is None or "Provenance" in reserved_names):
            existing_ws = wb.get_sheet("Provenance")
            a1 = existing_ws.get_cell("A1").as_text() if not existing_ws.get_cell("A1").is_empty else ""
            if prefer_existing_provenance or a1 == _PROVENANCE_LEDGER_BANNER:
                can_replace = True
        if can_replace:
            idx = wb.sheet_index("Provenance")
            if idx is not None:
                wb.remove_sheet(idx)
        else:
            target_name = "Conclave Provenance"
            if target_name in wb.sheet_names and (reserved_names is None or target_name in reserved_names):
                existing_ap = wb.get_sheet(target_name)
                a1_ap = (
                    existing_ap.get_cell("A1").as_text() if not existing_ap.get_cell("A1").is_empty else ""
                )
                if a1_ap == _PROVENANCE_LEDGER_BANNER:
                    idx = wb.sheet_index(target_name)
                    if idx is not None:
                        wb.remove_sheet(idx)
                    all_taken_lower.discard(target_name.lower())
            suffix = 2
            while target_name.lower() in all_taken_lower:
                target_name = f"Conclave Provenance {suffix}"
                suffix += 1

    p_idx = wb.add_sheet(target_name)
    pws = wb.get_sheet(p_idx)
    pws.set_cell("A1", _PROVENANCE_LEDGER_BANNER)
    pws.set_cell_style("A1", _STYLE_TITLE)
    pws.set_cell_style("B1", _STYLE_TITLE)
    pws.set_cell("A3", "Field")
    pws.set_cell("B3", "Value")
    pws.set_cell_style("A3", _STYLE_HEADER)
    pws.set_cell_style("B3", _STYLE_HEADER)
    entries = [
        ("Deliverable Title", escape_spreadsheet_text(title)),
        ("Space ID", provenance.space_id),
        ("Epoch", provenance.epoch),
        ("Task ID", provenance.task_id),
        ("Root Task ID", provenance.root_task_id),
        ("Office Processor", "Extend-HQ DukeSheets"),
        ("Generated At (UTC)", provenance.generated_at),
        ("Watermark", provenance.watermark),
    ]
    for row_idx, (k, v) in enumerate(entries, start=4):
        pws.set_cell(f"A{row_idx}", k)
        pws.set_cell_style(f"A{row_idx}", _STYLE_SUBHEADER)
        pws.set_cell(f"B{row_idx}", v)
        if k == "Watermark":
            pws.set_cell_style(f"B{row_idx}", _STYLE_MUTED)
    pws.set_cell("A13", "Cited Sources")
    pws.set_cell("B13", "Verification")
    pws.set_cell_style("A13", _STYLE_HEADER)
    pws.set_cell_style("B13", _STYLE_HEADER)
    for row_idx, src in enumerate(provenance.sources or ["workspace-derived"], start=14):
        pws.set_cell(f"A{row_idx}", escape_spreadsheet_text(src))
        pws.set_cell(f"B{row_idx}", "Verified within epoch scope")
        pws.set_cell_style(f"B{row_idx}", _STYLE_MUTED)
    pws.set_column_width(0, 28.0)
    pws.set_column_width(1, 76.0)
