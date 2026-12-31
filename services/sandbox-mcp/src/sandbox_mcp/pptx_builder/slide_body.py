from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.assets import SlideImageAsset
from sandbox_mcp.pptx_builder.callouts import _add_callout
from sandbox_mcp.pptx_builder.cards import _add_column_cards
from sandbox_mcp.pptx_builder.chart_body import _add_chart_body
from sandbox_mcp.pptx_builder.icon_grid import _add_icon_grid
from sandbox_mcp.pptx_builder.image_body import _add_image_body
from sandbox_mcp.pptx_builder.kpi_strip import _add_metrics
from sandbox_mcp.pptx_builder.process_steps import _add_process_steps
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.table_body import _add_table_body
from sandbox_mcp.pptx_builder.text_body import _add_text_body

_MAIN_PARTS = ("columns", "icon_items", "steps", "table", "chart", "bullets", "text")


def _add_slide_body(pen: SlidePen, sec: dict[str, Any], box: Box, image: SlideImageAsset | None) -> None:
    """Render KPI strips, charts, tables, images, column cards, icon grids, process timelines, and callouts
    strictly inside `box` with canvas-scaled editorial proportions."""
    area = box
    callout_box = None
    if sec["callout"]:
        h = min(pen.emu(680_000), max(pen.emu(480_000), int(box.h * 0.145)))
        callout_box = box._replace(y=box.bottom - h, h=h)
        area = box._replace(h=box.h - h - pen.emu(150_000))
    if sec["metrics"]:
        has_main_part = image is not None or any(sec[name] for name in _MAIN_PARTS)
        used = _add_metrics(pen, sec["metrics"], area, are_all_there_is=not has_main_part)
        area = area._replace(y=area.y + used, h=area.h - used)
    _add_main_part(pen, sec, area._replace(h=max(pen.emu(800_000), area.h)), image)
    if callout_box is not None:
        _add_callout(pen, sec["callout"], callout_box)


def _add_main_part(pen: SlidePen, sec: dict[str, Any], area: Box, image: SlideImageAsset | None) -> None:
    text, bullets = sec["text"], sec["bullets"]
    if sec["chart"]:
        _add_chart_body(pen, sec, area)
    elif image is not None:
        _add_image_body(pen, image, sec, area)
    elif sec["steps"]:
        _add_process_steps(pen, sec["steps"], area)
    elif sec["icon_items"]:
        _add_icon_grid(pen, sec["icon_items"], area)
    elif sec["table"]:
        _add_table_body(pen, sec["table"], text, bullets, area)
    elif sec["columns"]:
        _add_column_cards(pen, sec["columns"], area)
    elif len(bullets) >= 6 and not text:
        middle = (len(bullets) + 1) // 2
        columns = [
            {"heading": "Key Points", "bullets": bullets[:middle]},
            {"heading": "Additional Detail", "bullets": bullets[middle:]},
        ]
        _add_column_cards(pen, columns, area)
    else:
        _add_text_body(pen, text, bullets, area)
