from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.table_data import TableData, _read_table
from sandbox_mcp.pptx_builder.table_sizes import TableSizes, _table_sizes
from sandbox_mcp.pptx_builder.text_xml import _esc_attr, _esc_text
from sandbox_mcp.pptx_builder.theme_colors import _is_tinted


def _table_shape(pen: SlidePen, name: str, box: Box, table: dict[str, Any]) -> str:
    shape, _ = _table_shape_sized(pen, name, box, table)
    return shape


def _table_shape_sized(
    pen: SlidePen, name: str, box: Box, table: dict[str, Any], *, least_h: int = 0
) -> tuple[str, int]:
    """The table, at most as high as the box and where possible `least_h` high, and the height it has."""
    data = _read_table(table)
    sizes = _table_sizes(pen, data, box.w, box.h, least_h)
    grid = "".join(f'<a:gridCol w="{w}"/>' for w in sizes.widths)
    rows = "".join([_heading_row_xml(pen, data, sizes), *_body_rows_xml(pen, data, sizes)])
    h = min(box.h, sizes.height)
    shape = (
        "<p:graphicFrame>"
        f'<p:nvGraphicFramePr><p:cNvPr id="{pen.seq.next()}" name="{_esc_attr(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{box.x}" y="{box.y}"/><a:ext cx="{box.w}" cy="{h}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid}</a:tblGrid>{rows}</a:tbl>'
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )
    return shape, h


def _heading_row_xml(pen: SlidePen, data: TableData, sizes: TableSizes) -> str:
    theme = pen.theme
    cells = [
        _cell_xml(
            pen,
            data.columns[i],
            _run_props(sizes.heading_font, theme.table_hdr_fg, theme.heading_font, bold=True),
            align="r" if is_numeric else "l",
            fill=theme.table_hdr_bg,
            bottom=_line_xml("lnB", theme.accent, pen.emu(19_050)),
        )
        for i, is_numeric in enumerate(data.numeric)
    ]
    return f'<a:tr h="{sizes.heading_h}">{"".join(cells)}</a:tr>'


def _body_rows_xml(pen: SlidePen, data: TableData, sizes: TableSizes) -> list[str]:
    theme = pen.theme
    base_fill = theme.surface if _is_tinted(theme) else theme.bg
    bottom = _line_xml("lnB", theme.border, pen.emu(9_525))
    found = []
    for r, row in enumerate(data.rows):
        is_total = data.has_total and r == len(data.rows) - 1
        fill = theme.table_total_bg if is_total else (theme.table_zebra if r % 2 == 1 else base_fill)
        color = theme.title if is_total else theme.text
        cells = []
        for i, is_numeric in enumerate(data.numeric):
            bold = is_total or (i == 0 and len(data.rows) <= 12)
            cells.append(
                _cell_xml(
                    pen,
                    row[i],
                    _run_props(sizes.body_font, color, theme.body_font, bold=bold),
                    align="r" if is_numeric else "l",
                    fill=fill,
                    top=_line_xml("lnT", theme.accent if is_total else None, pen.emu(19_050)),
                    bottom=bottom,
                )
            )
        found.append(f'<a:tr h="{sizes.row_heights[r]}">{"".join(cells)}</a:tr>')
    return found


def _line_xml(tag: str, color: str | None, w: int) -> str:
    if not color:
        return f"<a:{tag}><a:noFill/></a:{tag}>"
    return f'<a:{tag} w="{w}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:{tag}>'


def _run_props(size: int, color: str, font: str, *, bold: bool) -> str:
    font = _esc_attr(font)
    weight = ' b="1"' if bold else ""
    return (
        f'<a:rPr lang="en-US" sz="{size}"{weight} dirty="0">'
        f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
        f'<a:latin typeface="{font}"/><a:cs typeface="{font}"/></a:rPr>'
    )


def _cell_xml(
    pen: SlidePen,
    text: str,
    run_props: str,
    *,
    align: str,
    fill: str,
    bottom: str,
    top: str = "<a:lnT><a:noFill/></a:lnT>",
) -> str:
    side, end = pen.emu(91_440), pen.emu(52_000)
    return (
        "<a:tc>"
        '<a:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>'
        f'<a:p><a:pPr algn="{align}"/>'
        f"<a:r>{run_props}<a:t>{_esc_text(text)}</a:t></a:r></a:p></a:txBody>"
        f'<a:tcPr marL="{side}" marR="{side}" marT="{end}" marB="{end}" anchor="ctr">'
        "<a:lnL><a:noFill/></a:lnL><a:lnR><a:noFill/></a:lnR>"
        f"{top}{bottom}"
        f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
        "</a:tcPr>"
        "</a:tc>"
    )
