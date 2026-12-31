from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.card_text import CardText, _card_tone, _first_text, _read_bullets
from sandbox_mcp.pptx_builder.icons import _icon_shapes
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen


def _add_column_cards(pen: SlidePen, columns: list[dict[str, Any]], area: Box) -> None:
    columns = columns[:3]
    gap = pen.emu(220_000)
    w = (area.w - gap * (len(columns) - 1)) // len(columns)
    cards = [
        CardText(
            heading=_first_text(column, ("heading", "title", "name"), f"Column {i + 1}"),
            text=_first_text(column, ("text", "body", "summary")),
            bullets=_read_bullets(column, ("bullets", "items", "points")),
        )
        for i, column in enumerate(columns)
    ]
    needed = max(
        _column_card_height(pen, card, w, has_icon=bool(column.get("icon")))
        for card, column in zip(cards, columns)
    )
    h = area.h
    if needed < int(area.h * 0.78):
        h = max(int(area.h * 0.56), min(area.h, needed + pen.emu(240_000)))
    y = area.y + max(0, (area.h - h) // 2)
    for i, (card, column) in enumerate(zip(cards, columns)):
        _add_column_card(pen, i, card, column, Box(area.x + i * (w + gap), y, w, h))


def _column_card_height(pen: SlidePen, card: CardText, w: int, *, has_icon: bool) -> int:
    inner_w = w - pen.emu(185_000) - pen.emu(175_000)
    if has_icon:
        heading_h = pen.emu(640_000)
    else:
        heading_h = pen.height([card.heading], inner_w, pen.pt(1450), bold=True) + pen.emu(240_000)
    size = pen.pt(1250 if len(card.bullets) <= 5 else 1150)
    body_h = pen.height(card.lines, max(300_000, inner_w - pen.emu(220_000)), size, after=650)
    return pen.emu(50_000) + heading_h + body_h + pen.emu(420_000)


def _add_column_card(pen: SlidePen, i: int, card: CardText, column: dict[str, Any], box: Box) -> None:
    tone = _card_tone(pen.theme, column.get("tone"), i, is_accent=i == 0)
    bar_h = pen.emu(50_000)
    pen.card(f"ColCard_{i}", box, radius=4000)
    bar = Box(box.x + pen.emu(95_000), box.y, max(100_000, box.w - pen.emu(190_000)), bar_h)
    pen.rect(f"ColAccent_{i}", bar, tone.color, tone.scheme)

    inner_w = box.w - pen.emu(185_000) - pen.emu(175_000)
    icon = column.get("icon")
    has_icon = bool(icon) and _add_icon_and_heading(pen, i, card, icon, tone.icon_color(pen.theme), box)
    if has_icon:
        body_y = box.y + pen.emu(630_000)
        heading, heading_h = [], 0
    else:
        body_y = box.y + bar_h + pen.emu(10_000)
        size = pen.pt(1450)
        heading = [pen.heading(card.heading, size, spc_aft=pen.pt(850))]
        heading_h = pen.height([card.heading], inner_w, size, bold=True) + pen.emu(220_000)
    size = pen.fit(
        card.lines,
        max(300_000, inner_w - pen.emu(210_000)),
        max(pen.emu(600_000), box.bottom - body_y - heading_h - pen.emu(220_000)),
        base=1250 if len(card.bullets) <= 5 else 1150,
        least=900,
        gap=6.5,
    )
    text = [pen.body(card.text, size, after=pen.pt(750), spacing=122_000)] if card.text else []
    bullets = pen.bullets(card.bullets, size, after=600, color=tone.color, scheme=tone.scheme)
    pen.text(
        f"ColBody_{i}",
        Box(box.x, body_y, box.w, max(pen.emu(300_000), box.bottom - body_y)),
        heading + text + bullets,
        insets=(
            pen.emu(185_000),
            pen.emu(60_000 if has_icon else 140_000),
            pen.emu(175_000),
            pen.emu(125_000),
        ),
    )


def _add_icon_and_heading(pen: SlidePen, i: int, card: CardText, icon: Any, color: str, box: Box) -> bool:
    size = pen.emu(400_000)
    left = pen.emu(170_000)
    shapes = _icon_shapes(
        pen, f"ColIcon_{i}", icon, box.x + left, box.y + pen.emu(155_000), size, color=color, badge=True
    )
    if not shapes:
        return False
    pen.shapes.extend(shapes)
    heading_box = Box(
        box.x + left + size + pen.emu(120_000),
        box.y + pen.emu(145_000),
        max(400_000, box.w - pen.emu(340_000) - size - pen.emu(120_000)),
        pen.emu(430_000),
    )
    font_size = pen.fit([card.heading], heading_box.w, heading_box.h, base=1450, least=1150, bold=True)
    pen.text(f"ColHdr_{i}", heading_box, [pen.heading(card.heading, font_size)], anchor="ctr")
    return True
