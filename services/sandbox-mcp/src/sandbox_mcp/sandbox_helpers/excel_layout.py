from __future__ import annotations

import math
import os
from typing import Any

from sandbox_mcp.sandbox_helpers.cells import _assign_cell
from sandbox_mcp.sandbox_helpers.dynamic_arrays import _inject_dynamic_array_metadata


class ReportLayout:
    def add_note(self, sheet: Any, text: str, *, start_row: int | None = None, start_col: int = 1) -> int:
        ws = self._ws(sheet)
        st = self._styles()
        r = start_row if start_row is not None else self._cursors.get(ws.title, 1)
        c = _assign_cell(ws, r, start_col, text)
        c.font = st["note_font"]
        self._cursors[ws.title] = max(self._cursors.get(ws.title, 1), r + 2)
        return r

    def add_chart_image(
        self,
        sheet: Any,
        image_path: str,
        *,
        anchor: str | None = None,
        width: int | None = None,
        height: int | None = None,
    ) -> None:
        from openpyxl.drawing.image import Image as XLImage

        ws = self._ws(sheet)
        img = XLImage(image_path)
        if width is not None:
            img.width = width
        if height is not None:
            img.height = height
        pos = anchor or f"A{self._cursors.get(ws.title, 1)}"
        ws.add_image(img, pos)
        if anchor is None:
            px_h = float(getattr(img, "height", 0) or 360)
            row_span = max(12, math.ceil(px_h / 20.0) + 2)
            cur = self._cursors.get(ws.title, 1)
            self._cursors[ws.title] = max(cur, cur + row_span)

    def autofit(self, sheet: Any | None = None, *, min_width: int = 10, max_width: int = 42) -> None:
        from openpyxl.utils import get_column_letter

        targets = [self._ws(sheet)] if sheet is not None else list(self.wb.worksheets)
        for ws in targets:
            for col_cells in ws.columns:
                max_len = min_width
                col_idx = col_cells[0].column
                for cell in col_cells:
                    val = cell.value
                    if val is None:
                        continue
                    f_text = getattr(val, "text", None)
                    if (isinstance(val, str) and val.startswith("=")) or (
                        isinstance(f_text, str) and f_text.startswith("=")
                    ):
                        length = 12
                    else:
                        s = str(val)
                        length = max((len(line) for line in s.splitlines()), default=0)
                    max_len = max(max_len, length)
                ws.column_dimensions[get_column_letter(col_idx)].width = min(
                    max_width, max(min_width, max_len + 3)
                )
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            self._autofitted.add(ws.title)

    def save(self, path: str) -> str:
        for ws in self.wb.worksheets:
            if ws.title not in self._autofitted:
                self.autofit(ws)
        parent = os.path.dirname(path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        self.wb.save(path)
        if self._da_cells:
            _inject_dynamic_array_metadata(path, {(ws.title, coord) for ws, coord in self._da_cells})
        return path
