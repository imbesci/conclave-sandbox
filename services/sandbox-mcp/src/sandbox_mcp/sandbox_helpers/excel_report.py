from __future__ import annotations

from typing import Any

from sandbox_mcp.sandbox_helpers.cells import (
    Formula,
    _assign_cell,
    _clean_sheet_name,
    _excel_fmt,
    _unique_sheet_name,
)
from sandbox_mcp.sandbox_helpers.excel_layout import ReportLayout
from sandbox_mcp.sandbox_helpers.excel_tables import ReportTables
from sandbox_mcp.sandbox_helpers.palette import _THEMES


class ExcelReport(ReportTables, ReportLayout):
    """High-level styled Excel workbook builder over ``openpyxl`` with formulas, formats, KPIs, and autofit."""

    def __init__(
        self, title: str = "", subtitle: str = "", *, palette: str = "navy", font: str = "Calibri"
    ) -> None:
        from openpyxl import Workbook

        self.wb = Workbook()
        self._has_default = True
        self.title = title
        self.subtitle = subtitle
        self.font_name = font
        self.theme = _THEMES.get(palette, _THEMES["navy"])
        self._cursors: dict[str, int] = {}
        self._autofitted: set[str] = set()
        self._sheet_aliases: dict[str, str] = {}
        self._da_cells: set[tuple[Any, str]] = set()

    def _styles(self) -> dict[str, Any]:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

        t = self.theme
        thin = Side(style="thin", color=t["border"])
        med_primary = Side(style="medium", color=t["primary"])
        double_primary = Side(style="double", color=t["primary"])
        return {
            "title_font": Font(name=self.font_name, size=15, bold=True, color=t["primary"]),
            "subtitle_font": Font(name=self.font_name, size=10, italic=True, color=t["muted"]),
            "section_font": Font(name=self.font_name, size=11, bold=True, color=t["primary"]),
            "header_font": Font(name=self.font_name, size=10, bold=True, color=t["header_fg"]),
            "header_fill": PatternFill("solid", fgColor=t["primary"]),
            "body_font": Font(name=self.font_name, size=10, color=t["text"]),
            "total_font": Font(name=self.font_name, size=10, bold=True, color=t["text"]),
            "note_font": Font(name=self.font_name, size=9, italic=True, color=t["muted"]),
            "kpi_label_font": Font(name=self.font_name, size=9, bold=True, color=t["muted"]),
            "kpi_val_font": Font(name=self.font_name, size=13, bold=True, color=t["primary"]),
            "zebra_fill": PatternFill("solid", fgColor=t["zebra"]),
            "total_fill": PatternFill("solid", fgColor=t["total_bg"]),
            "kpi_fill": PatternFill("solid", fgColor=t["kpi_bg"]),
            "body_border": Border(bottom=thin),
            "header_border": Border(bottom=med_primary),
            "total_border": Border(top=thin, bottom=double_primary),
            "kpi_border": Border(left=thin, right=thin, top=thin, bottom=thin),
            "align_left": Alignment(horizontal="left", vertical="center"),
            "align_right": Alignment(horizontal="right", vertical="center"),
            "align_center": Alignment(horizontal="center", vertical="center", wrap_text=True),
        }

    def add_sheet(
        self,
        name: str,
        *,
        title: str | None = None,
        subtitle: str | None = None,
        freeze: str | None = None,
        gridlines: bool = False,
    ):
        if self._has_default:
            ws = self.wb.active
            ws.title = _clean_sheet_name(name)
            self._has_default = False
        else:
            ws = self.wb.create_sheet(title=_unique_sheet_name(name, self.wb.sheetnames))
        self._sheet_aliases[str(name)] = ws.title
        self._sheet_aliases[str(name).lower()] = ws.title
        self._sheet_aliases[ws.title.lower()] = ws.title
        ws.views.sheetView[0].showGridLines = gridlines
        st = self._styles()
        row = 1
        eff_title = self.title if title is None else title
        eff_sub = self.subtitle if subtitle is None else subtitle
        if eff_title:
            c = _assign_cell(ws, row, 1, eff_title)
            c.font = st["title_font"]
            ws.row_dimensions[row].height = 24
            row += 1
        if eff_sub:
            c = _assign_cell(ws, row, 1, eff_sub)
            c.font = st["subtitle_font"]
            ws.row_dimensions[row].height = 17
            row += 1
        if row > 1:
            row += 1
        self._cursors[ws.title] = row
        if freeze:
            ws.freeze_panes = freeze
        return ws

    def _ws(self, sheet: Any):
        if isinstance(sheet, str):
            raw = str(sheet)
            raw_low = raw.lower()
            alias_target = self._sheet_aliases.get(raw) or self._sheet_aliases.get(raw_low)
            if alias_target and alias_target in self.wb.sheetnames:
                if self._has_default and alias_target == self.wb.active.title:
                    self._has_default = False
                return self.wb[alias_target]
            for existing in self.wb.sheetnames:
                if existing.lower() == raw_low:
                    if self._has_default and existing == self.wb.active.title:
                        self._has_default = False
                    return self.wb[existing]
            if len(raw.strip()) <= 31:
                clean_low = _clean_sheet_name(raw).lower()
                for existing in self.wb.sheetnames:
                    if existing.lower() == clean_low:
                        if self._has_default and existing == self.wb.active.title:
                            self._has_default = False
                        return self.wb[existing]
            return self.add_sheet(sheet)
        if self._has_default and sheet is self.wb.active:
            self._has_default = False
        return sheet

    def add_kpis(
        self,
        sheet: Any,
        items: list[tuple[Any, ...]],
        *,
        start_row: int | None = None,
        start_col: int = 1,
    ) -> int:
        """Write a clean horizontal KPI card row: ``[(label, value), (label, value, fmt), ...]``."""
        ws = self._ws(sheet)
        st = self._styles()
        r = start_row if start_row is not None else self._cursors.get(ws.title, 1)
        ws.row_dimensions[r].height = 18
        ws.row_dimensions[r + 1].height = 24
        for idx, item in enumerate(items):
            label = item[0]
            val = item[1]
            fmt = item[2] if len(item) > 2 else None
            col = start_col + idx
            lc = _assign_cell(ws, r, col, str(label))
            lc.font = st["kpi_label_font"]
            lc.fill = st["kpi_fill"]
            lc.alignment = st["align_center"]
            lc.border = st["kpi_border"]

            vc = _assign_cell(
                ws, r + 1, col, val, allow_formula=isinstance(val, Formula), da_cells=self._da_cells
            )
            vc.font = st["kpi_val_font"]
            vc.fill = st["kpi_fill"]
            vc.alignment = st["align_center"]
            vc.border = st["kpi_border"]
            nf = _excel_fmt(fmt)
            if nf:
                vc.number_format = nf
        self._cursors[ws.title] = max(self._cursors.get(ws.title, 1), r + 3)
        return r + 1


def write_excel(
    path: str,
    sheets: dict[str, Any],
    *,
    title: str = "",
    subtitle: str = "",
    formats: dict[str | int, str] | None = None,
    total_row: bool = False,
    palette: str = "navy",
) -> str:
    """One-call styled multi-sheet Excel export.

    Each value in ``sheets`` may be a DataFrame / list-of-dicts / list-of-lists, or a dict of kwargs for ``add_table``
    (``{"data": df, "formats": {...}, "total_row": True, "title": "...", "kpis": [...], "note": "..."}``).
    """
    rep = ExcelReport(title=title, subtitle=subtitle, palette=palette)
    for name, spec in sheets.items():
        if isinstance(spec, dict) and "data" in spec:
            ws = rep.add_sheet(
                name, title=spec.get("sheet_title", title or name), subtitle=spec.get("subtitle", subtitle)
            )
            if spec.get("kpis"):
                rep.add_kpis(ws, spec["kpis"])
            rep.add_table(
                ws,
                spec["data"],
                headers=spec.get("headers"),
                title=spec.get("title"),
                formats=spec.get("formats", formats),
                formulas=spec.get("formulas"),
                total_row=spec.get("total_row", total_row),
                total_formulas=spec.get("total_formulas"),
                total_label=spec.get("total_label", "Total"),
            )
            if spec.get("note"):
                rep.add_note(ws, spec["note"])
        else:
            ws = rep.add_sheet(name, title=title or name, subtitle=subtitle)
            rep.add_table(ws, spec, formats=formats, total_row=total_row)
    return rep.save(path)
