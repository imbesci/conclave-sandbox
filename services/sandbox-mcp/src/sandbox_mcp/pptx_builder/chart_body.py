from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.card_text import _text_lines
from sandbox_mcp.pptx_builder.chart_fallback import _add_simple_bar_chart
from sandbox_mcp.pptx_builder.charts import _render_chart_png
from sandbox_mcp.pptx_builder.pictures import _pic_shape
from sandbox_mcp.pptx_builder.side_text import _add_side_panel
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.tables import _table_shape
from sandbox_mcp.pptx_builder.theme_colors import _is_tinted


def _add_chart_body(pen: SlidePen, sec: dict[str, Any], area: Box) -> None:
    """Add the chart, and beside it the table or the text of the slide."""
    has_side = bool(sec["bullets"] or sec["text"] or sec["table"])
    chart_box = area._replace(w=int(area.w * 0.58)) if has_side else area
    png = _render_chart_png(
        sec["chart"], chart_box.w, chart_box.h, pen.theme, custom_fonts=pen.assets.custom_fonts
    )
    if png:
        _add_chart_picture(pen, png, chart_box)
    else:
        _add_simple_bar_chart(pen, sec["chart"], chart_box)
    if not has_side:
        return
    gap = pen.emu(220_000)
    side_box = area._replace(x=area.x + chart_box.w + gap, w=area.w - chart_box.w - gap)
    if sec["table"]:
        pen.shapes.append(_table_shape(pen, "SideTable", side_box, sec["table"]))
        return
    size = pen.fit(
        _text_lines(sec["text"], sec["bullets"]),
        side_box.w - pen.emu(340_000),
        side_box.h - pen.emu(540_000),
        base=1200,
        least=900,
        gap=6.0,
    )
    names = ("SideCard", "SideBar", "SideBody")
    _add_side_panel(pen, names, "Key Takeaways", sec["text"], sec["bullets"], size, side_box)


def _add_chart_picture(pen: SlidePen, png: bytes, box: Box) -> None:
    rel_id = pen.add_media("chart.png", png)
    fill = pen.theme.surface if _is_tinted(pen.theme) else pen.theme.bg
    pen.card("ChartFrame", box, radius=3000, fill=fill)
    pad = pen.emu(60_000)
    pen.shapes.append(
        _pic_shape(pen.seq, "ChartImg", rel_id, box.x + pad, box.y + pad, box.w - 2 * pad, box.h - 2 * pad)
    )
