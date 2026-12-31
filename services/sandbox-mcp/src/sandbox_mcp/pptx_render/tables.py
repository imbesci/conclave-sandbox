from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_render.painter import Placement, SlidePainter
from sandbox_mcp.pptx_render.paragraphs import TextDefaults
from sandbox_mcp.pptx_render.text_boxes import _draw_text_box
from sandbox_mcp.pptx_templates.shape_reading import _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_A

_MAX_COLUMNS = 40
_MAX_ROWS = 120


def _draw_table(painter: SlidePainter, node: LET._Element, placement: Placement) -> None:
    table = node.find(f".//{{{_NS_A}}}tbl")
    if table is None:
        return
    x, y, cx, cy = _extract_xfrm_bounds(node)
    if cx <= 0 or cy <= 0:
        return
    grid = table.findall(f"{{{_NS_A}}}tblGrid/{{{_NS_A}}}gridCol")[:_MAX_COLUMNS]
    widths = [w for w in (_safe_int(column.get("w"), 0) for column in grid) if w > 0]
    if not widths:
        return
    for row in table.findall(f"{{{_NS_A}}}tr")[:_MAX_ROWS]:
        row_h = max(60_000, _safe_int(row.get("h"), 360_000))
        cell_x = x
        for i, cell in enumerate(row.findall(f"{{{_NS_A}}}tc")[:_MAX_COLUMNS]):
            cell_w = widths[i] if i < len(widths) else widths[-1]
            left, top, w, h = placement.box(painter.size, cell_x, y, cell_w, row_h)
            _draw_cell(painter, cell, (left, top, max(1.0, w), max(1.0, h)))
            cell_x += cell_w
        y += row_h


def _draw_cell(painter: SlidePainter, cell: LET._Element, box: tuple[float, float, float, float]) -> None:
    x, y, w, h = box
    props = cell.find(f"{{{_NS_A}}}tcPr")
    fill = painter.look.fill_of(props)
    if fill:
        painter.draw.rectangle([x, y, x + w, y + h], fill=fill)
    if props is not None:
        _draw_cell_borders(painter, props, box)
    text_body = cell.find(f"{{{_NS_A}}}txBody")
    if text_body is None:
        return
    left = _margin(props, "marL", 91_440) * painter.size.x_scale
    right = _margin(props, "marR", 91_440) * painter.size.x_scale
    top = _margin(props, "marT", 45_720) * painter.size.y_scale
    bottom = _margin(props, "marB", 45_720) * painter.size.y_scale
    text_box = (x + left, y + top, max(6.0, w - left - right), max(6.0, h - top - bottom))
    look = painter.look
    defaults = TextDefaults(int(1100 * painter.size.text_scale), False, "l", look.text_color, look.serif)
    _draw_text_box(painter, text_body, text_box, defaults)


def _margin(props: LET._Element | None, name: str, default: int) -> int:
    return _safe_int(props.get(name) if props is not None else None, default)


def _draw_cell_borders(
    painter: SlidePainter, props: LET._Element, box: tuple[float, float, float, float]
) -> None:
    x, y, w, h = box
    edges = {
        "lnT": [(x, y), (x + w, y)],
        "lnB": [(x, y + h), (x + w, y + h)],
        "lnL": [(x, y), (x, y + h)],
        "lnR": [(x + w, y), (x + w, y + h)],
    }
    for name, points in edges.items():
        line = props.find(f"{{{_NS_A}}}{name}")
        color = painter.look.fill_of(line)
        if color and line is not None:
            thickness = round(_safe_int(line.get("w"), 9525) * painter.size.y_scale)
            painter.draw.line(points, fill=color, width=max(1, min(12, thickness)))
