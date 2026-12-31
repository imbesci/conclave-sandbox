from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.card_text import CardText, _card_tone, _first_text, _read_bullets
from sandbox_mcp.pptx_builder.icons import _icon_shapes
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_icons.names import resolve_icon_name


def _add_icon_grid(pen: SlidePen, items: list[dict[str, Any]], area: Box) -> None:
    """Render a 2–6 card executive icon grid (2x1, 3x1, 4x1, 2x2, 3x2) with themed vector or corporate pack icons."""
    items = items[:6]
    columns = {4: 2}.get(len(items), min(3, len(items)))
    rows = 1 if len(items) <= 3 else 2
    cards = [
        CardText(
            heading=_first_text(item, ("heading", "title", "label"), f"Pillar {i + 1}"),
            text=_first_text(item, ("text", "body", "description")),
            bullets=_read_bullets(item, ("bullets", "points")),
        )
        for i, item in enumerate(items)
    ]
    gap = pen.emu(210_000)
    w = (area.w - gap * (columns - 1)) // columns
    h = (area.h - gap * (rows - 1)) // rows
    y = area.y
    if rows == 1:
        needed = max(_grid_card_height(pen, card, w) for card in cards)
        if needed < int(area.h * 0.76):
            h = max(int(area.h * 0.56), min(area.h, needed + pen.emu(200_000)))
            y = area.y + max(0, (area.h - h) // 2)
    for i, (card, item) in enumerate(zip(cards, items)):
        box = Box(area.x + i % columns * (w + gap), y + i // columns * (h + gap), w, h)
        _add_grid_card(pen, i, card, item, box, is_low=rows == 2)


def _grid_card_height(pen: SlidePen, card: CardText, w: int) -> int:
    return (
        pen.emu(820_000)
        + pen.height([card.heading], w - pen.emu(320_000), pen.pt(1400), bold=True)
        + pen.height(card.lines, w - pen.emu(340_000), pen.pt(1200))
        + pen.emu(360_000)
    )


def _add_grid_card(
    pen: SlidePen, i: int, card: CardText, item: dict[str, Any], box: Box, *, is_low: bool
) -> None:
    """A low card has its heading beside the icon, a high one under it."""
    tone = _card_tone(pen.theme, item.get("tone"), i, is_accent=i % 2 == 0)
    pen.card(f"GridCard_{i}", box, radius=4500)
    bar = Box(box.x + pen.emu(90_000), box.y, max(100_000, box.w - pen.emu(180_000)), pen.emu(44_000))
    pen.rect(f"GridBar_{i}", bar, tone.color, tone.scheme)
    left = pen.emu(165_000)
    icon_size = min(pen.emu(460_000), max(pen.emu(300_000), int(box.h * 0.24)))
    pen.shapes.extend(
        _icon_shapes(
            pen,
            f"GridIcon_{i}",
            item.get("icon") or card.heading,
            box.x + left,
            box.y + pen.emu(155_000),
            icon_size,
            color=tone.icon_color(pen.theme),
            badge=True,
            fallback=resolve_icon_name(card.heading) or "layers",
        )
    )
    heading: list[str] = []
    if is_low:
        _add_heading_beside_icon(pen, i, card.heading, box, icon_size)
        body_y = box.y + left + icon_size + pen.emu(85_000)
    else:
        body_y = box.y + left + icon_size + pen.emu(125_000)
        heading = [pen.heading(card.heading, pen.pt(1450), spc_aft=pen.pt(700))]
    size = pen.fit(
        card.lines,
        max(300_000, box.w - pen.emu(330_000)),
        max(pen.emu(400_000), box.bottom - body_y - pen.emu(115_000)),
        base=1150 if is_low else 1250,
        least=900,
        gap=5.5,
    )
    text = [pen.body(card.text, size, after=pen.pt(550), spacing=120_000)] if card.text else []
    bullets = pen.bullets(
        card.bullets, size, after=450, spacing=116_000, color=tone.color, scheme=tone.scheme
    )
    pen.text(
        f"GridBody_{i}",
        Box(box.x, body_y, box.w, max(pen.emu(300_000), box.bottom - body_y)),
        heading + text + bullets,
        insets=(left, pen.emu(40_000), pen.emu(155_000), pen.emu(115_000)),
    )


def _add_heading_beside_icon(pen: SlidePen, i: int, heading: str, box: Box, icon_size: int) -> None:
    heading_box = Box(
        box.x + pen.emu(165_000) + icon_size + pen.emu(120_000),
        box.y + pen.emu(150_000),
        max(400_000, box.w - pen.emu(310_000) - icon_size - pen.emu(120_000)),
        icon_size + pen.emu(40_000),
    )
    size = pen.fit([heading], heading_box.w, heading_box.h, base=1350, least=1050, bold=True)
    pen.text(f"GridHdr_{i}", heading_box, [pen.heading(heading, size)], anchor="ctr")
