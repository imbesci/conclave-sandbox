"""A slide with a table: on its own, or with text beside it or under it."""

from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.card_text import _text_lines
from sandbox_mcp.pptx_builder.side_text import _add_side_panel, _side_paragraphs
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.table_data import _column_count
from sandbox_mcp.pptx_builder.tables import _table_shape_sized


def _add_table_body(pen: SlidePen, table: dict[str, Any], text: str, bullets: list[str], area: Box) -> None:
    if not text and not bullets:
        _add_table_with_footnote(pen, table, area)
        return
    columns = _column_count(table)
    is_wide = columns >= 6 or int(area.w * 0.62) / max(1, columns) < pen.emu(1_220_000)
    if is_wide:
        _add_table_above_text(pen, table, text, bullets, area)
    else:
        _add_table_beside_text(pen, table, text, bullets, area)


def _add_table_with_footnote(pen: SlidePen, table: dict[str, Any], area: Box) -> None:
    footnote = str(table.get("footnote") or "").strip()
    box = area._replace(h=area.h - (pen.emu(280_000) if footnote else 0))
    shape, h = _table_shape_sized(pen, "DataTable", box, table)
    lower = max(0, (box.h - h) // 3) if h < int(box.h * 0.80) else 0
    if lower > 0:
        box = box._replace(y=box.y + lower, h=box.h - lower)
        shape, h = _table_shape_sized(pen, "DataTable", box, table)
    pen.shapes.append(shape)
    if footnote:
        note_box = Box(area.x, box.y + h + pen.emu(55_000), area.w, pen.emu(240_000))
        pen.text("TableFootnote", note_box, [pen.note(footnote, pen.pt(900))])


def _add_table_beside_text(
    pen: SlidePen, table: dict[str, Any], text: str, bullets: list[str], area: Box
) -> None:
    table_w = int(area.w * 0.62)
    gap = pen.emu(220_000)
    side_w = area.w - table_w - gap
    text_w = max(260_000, max(300_000, side_w - pen.emu(340_000)) - pen.emu(160_000))
    lines = _text_lines(text, bullets)
    size = pen.fit(lines, text_w, area.h - pen.emu(560_000), base=1200, least=900, gap=6.0)
    needed = (
        pen.emu(48_000) + pen.emu(480_000) + pen.height(lines, text_w, size, after=600) + pen.emu(340_000)
    )
    panel_h = min(area.h, max(int(area.h * 0.46), needed))
    table_box = area._replace(w=table_w)
    shape, table_h = _table_shape_sized(pen, "DataTable", table_box, table, least_h=panel_h)
    pair_h = min(area.h, max(table_h, panel_h))
    lower = max(0, (area.h - pair_h) // 3) if pair_h < int(area.h * 0.86) else 0
    if lower > 0:
        table_box = Box(area.x, area.y + lower, table_w, area.h - lower)
        shape, _ = _table_shape_sized(pen, "DataTable", table_box, table, least_h=pair_h)
    pen.shapes.append(shape)
    side_box = Box(area.x + table_w + gap, area.y + lower, side_w, pair_h)
    names = ("TblSideCard", "TblSideBar", "TblSideText")
    _add_side_panel(pen, names, "Highlights", text, bullets, size, side_box)


def _add_table_above_text(
    pen: SlidePen, table: dict[str, Any], text: str, bullets: list[str], area: Box
) -> None:
    gap = pen.emu(200_000)
    table_box = area._replace(h=int(area.h * 0.58))
    shape, table_h = _table_shape_sized(pen, "DataTable", table_box, table)
    middle = (len(bullets) + 1) // 2
    in_two = not text and len(bullets) >= 3
    texts = [("", bullets[:middle]), ("", bullets[middle:])] if in_two else [(text, bullets)]
    room = max(pen.emu(900_000), area.h - table_h - gap)
    size, strip_h = _measure_text_strip(pen, texts, area.w, room)
    total_h = table_h + gap + strip_h
    lower = max(0, (area.h - total_h) // 3) if total_h < int(area.h * 0.88) else 0
    if lower > 0:
        table_box = table_box._replace(y=area.y + lower)
        shape, table_h = _table_shape_sized(pen, "DataTable", table_box, table)
    pen.shapes.append(shape)
    strip = Box(area.x, area.y + lower + table_h + gap, area.w, strip_h)
    _add_text_strip(pen, texts, size, strip)


def _strip_column_width(pen: SlidePen, w: int, columns: int) -> int:
    inner_w = w - pen.emu(340_000)
    return (inner_w - pen.emu(240_000)) // 2 if columns == 2 else inner_w


def _measure_text_strip(
    pen: SlidePen, texts: list[tuple[str, list[str]]], w: int, room: int
) -> tuple[int, int]:
    """The font size of the text under a table, and the height of its card."""
    if len(texts) == 2:
        text_w = max(300_000, _strip_column_width(pen, w, 2) - pen.emu(180_000))
        least_h = pen.emu(1_050_000)
    else:
        text_w = max(400_000, w - pen.emu(520_000))
        least_h = pen.emu(1_000_000)
    columns = [_text_lines(*column) for column in texts]
    bar_h, heading_h = pen.emu(46_000), pen.emu(360_000)
    text_room = max(pen.emu(400_000), room - bar_h - heading_h - pen.emu(240_000))
    size = pen.fit(max(columns, key=len), text_w, text_room, base=1150, least=900, gap=5.5)
    needed = max(pen.height(lines, text_w, size, after=550) for lines in columns)
    return size, min(room, max(least_h, bar_h + heading_h + needed + pen.emu(340_000)))


def _add_text_strip(pen: SlidePen, texts: list[tuple[str, list[str]]], size: int, box: Box) -> None:
    bar_h, heading_h = pen.emu(46_000), pen.emu(360_000)
    pen.card("TblSideCard", box, radius=3800)
    bar = Box(box.x + pen.emu(95_000), box.y, max(100_000, box.w - pen.emu(190_000)), bar_h)
    pen.rect("TblSideBar", bar, pen.theme.accent, "accent1")
    x = box.x + pen.emu(170_000)
    heading_y = box.y + bar_h + pen.emu(85_000)
    heading = pen.heading("Key Actions & Highlights", pen.pt(1300))
    pen.text("TblSideHdr", Box(x, heading_y, box.w - pen.emu(340_000), heading_h), [heading])
    y = box.y + bar_h + heading_h + pen.emu(45_000)
    h = max(pen.emu(300_000), box.bottom - y - pen.emu(95_000))
    w = _strip_column_width(pen, box.w, len(texts))
    names = ("TblSideTextL", "TblSideTextR") if len(texts) == 2 else ("TblSideText",)
    for i, (name, (text, bullets)) in enumerate(zip(names, texts)):
        paragraphs = _side_paragraphs(pen, text, bullets, size, after=(600, 500), text_spacing=120_000)
        pen.text(name, Box(x + i * (w + pen.emu(240_000)), y, w, h), paragraphs)
