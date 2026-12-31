"""Chooses the widths, the heights and the font sizes with which a table fits in its place."""

from __future__ import annotations

from dataclasses import dataclass, replace

from sandbox_mcp.pptx_builder.slide_pen import SlidePen
from sandbox_mcp.pptx_builder.table_data import TableData
from sandbox_mcp.pptx_builder.text_fit import _estimate_wrapped_lines


@dataclass(frozen=True)
class TableSizes:
    widths: list[int]
    heading_font: int
    body_font: int
    heading_h: int
    row_heights: list[int]

    @property
    def height(self) -> int:
        return self.heading_h + sum(self.row_heights)


def _table_sizes(pen: SlidePen, data: TableData, w: int, h: int, least_h: int) -> TableSizes:
    widths = _column_widths(data, w)
    rows, columns = len(data.rows), len(data.numeric)
    if rows <= 6 and columns <= 6:
        heading_font, body_font = pen.pt(1150), pen.pt(1100)
    elif rows <= 10 and columns <= 8:
        heading_font, body_font = pen.pt(1050), pen.pt(1000)
    else:
        heading_font, body_font = pen.pt(950), pen.pt(900)
    smallest = pen.pt(800)
    sizes = _row_heights(pen, data, widths, heading_font, body_font)
    for step in range(1, 8):
        if sizes.height <= h or sizes.body_font <= smallest:
            break
        sizes = _row_heights(
            pen,
            data,
            widths,
            max(smallest, heading_font - step * 50),
            max(smallest, body_font - step * 50),
        )
    return _stretch_rows(pen, sizes, h, least_h)


def _column_widths(data: TableData, w: int) -> list[int]:
    """Divide the width by how long the texts of each column are."""
    weights: list[float] = []
    for i, is_numeric in enumerate(data.numeric):
        lengths = sorted([len(data.columns[i]), *(len(row[i]) for row in data.rows[:24])])
        length = 0.45 * lengths[int(0.9 * (len(lengths) - 1))] + 0.55 * lengths[-1]
        if is_numeric:
            weights.append(float(max(7.5, min(18.0, length + 2.8))))
        else:
            weights.append(float(max(8.0, min(38.0, length + 2.6))))
    total = sum(weights) or 1.0
    widths = [max(int(w * 0.06), int(w * (weight / total))) for weight in weights]
    if sum(widths) != w:
        scale = w / max(1, sum(widths))
        widths = [max(1, round(width * scale)) for width in widths]
        widths[-1] += w - sum(widths)
    return widths


def _row_heights(
    pen: SlidePen, data: TableData, widths: list[int], heading_font: int, body_font: int
) -> TableSizes:
    margins_w, margins_h = 2 * pen.emu(91_440), 2 * pen.emu(52_000)

    def most_lines(cells: list[str], font: int, *, bold: bool, bold_first: bool = False) -> int:
        return max(
            _estimate_wrapped_lines(
                cells[i],
                max(120_000, width - margins_w),
                sz_hundredths=font,
                bold=bold or (bold_first and i == 0),
            )
            for i, width in enumerate(widths)
        )

    heading_lines = most_lines(data.columns, heading_font, bold=True)
    heading_h = round((heading_lines * (heading_font / 100.0) * 1.24) * 12_700.0)
    row_heights = []
    for row in data.rows:
        lines = most_lines(row, body_font, bold=False, bold_first=len(data.rows) <= 12)
        text_h = round((lines * (body_font / 100.0) * 1.22) * 12_700.0)
        row_heights.append(max(pen.emu(340_000), text_h + margins_h + pen.emu(40_000)))
    return TableSizes(
        widths=widths,
        heading_font=heading_font,
        body_font=body_font,
        heading_h=max(pen.emu(400_000), heading_h + margins_h + pen.emu(50_000)),
        row_heights=row_heights,
    )


def _stretch_rows(pen: SlidePen, sizes: TableSizes, h: int, least_h: int) -> TableSizes:
    """Make the rows lower when the table is too high, or higher when it should fill more of its place."""
    total = sizes.height
    rows = len(sizes.row_heights)
    if total > h and total > 0:
        shrink = h / total
        return replace(
            sizes,
            heading_h=max(pen.emu(260_000), int(sizes.heading_h * shrink)),
            row_heights=[max(pen.emu(200_000), int(row_h * shrink)) for row_h in sizes.row_heights],
        )
    if least_h > total and rows > 0:
        wanted = min(h, least_h, sizes.heading_h + rows * pen.emu(640_000))
        extra = max(0, wanted - total) // rows
        return replace(sizes, row_heights=[row_h + extra for row_h in sizes.row_heights])
    return sizes
