from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from sandbox_mcp.pptx_builder.card_text import CardText, CardTone, _card_tone, _first_text, _read_bullets
from sandbox_mcp.pptx_builder.icons import _icon_shapes
from sandbox_mcp.pptx_builder.shapes import _ellipse_shape
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_templates.colors import contrast_ratio, ensure_contrast


@dataclass(frozen=True)
class ProcessStep:
    date: str
    number: str
    icon: Any
    tone: CardTone
    card: CardText


@dataclass(frozen=True)
class _StepSizes:
    node: int
    bar: int
    side_inset: int
    top_inset: int
    bottom_inset: int
    date_font: int
    heading_font: int
    body_font: int


def _add_process_steps(pen: SlidePen, raw_steps: list[dict[str, Any]], area: Box) -> None:
    """Render a 2–5 stage horizontal executive process or milestone timeline with dynamic card sizing
    and vertical visual centering (eliminating empty vertical voids on concise agenda/milestone slides)."""
    steps = [_read_step(pen, i, raw) for i, raw in enumerate(raw_steps[:5])]
    count = len(steps)
    sizes = _StepSizes(
        node=pen.emu(560_000),
        bar=pen.emu(48_000),
        side_inset=pen.emu(145_000),
        top_inset=pen.emu(145_000),
        bottom_inset=pen.emu(135_000),
        date_font=pen.pt(900),
        heading_font=pen.pt(1300 if count <= 4 else 1200),
        body_font=1150 if count <= 4 else 1050,
    )
    gap, node_gap = pen.emu(175_000), pen.emu(210_000)
    w = (area.w - gap * (count - 1)) // count
    room = max(pen.emu(1_200_000), area.h - sizes.node - node_gap - pen.emu(120_000))
    needed = max(_step_card_height(pen, step, sizes, w) for step in steps)
    card_h = max(int(room * 0.44), min(room, needed + pen.emu(220_000)))
    node_y = area.y + max(pen.emu(40_000), (area.h - (sizes.node + node_gap + card_h)) // 2)
    if count > 1:
        track_y = node_y + sizes.node // 2 - pen.emu(16_000)
        track = Box(area.x + w // 2, track_y, max(100_000, (count - 1) * (w + gap)), pen.emu(32_000))
        pen.rect("ProcessTrack", track, pen.theme.border)
    for i, step in enumerate(steps):
        x = area.x + i * (w + gap)
        _add_step_node(pen, i, step, x + w // 2 - sizes.node // 2, node_y, sizes.node)
        _add_step_card(pen, i, step, sizes, Box(x, node_y + sizes.node + node_gap, w, card_h))


def _read_step(pen: SlidePen, i: int, raw: dict[str, Any]) -> ProcessStep:
    return ProcessStep(
        date=_first_text(raw, ("date", "timeframe", "timing")),
        number=str(raw.get("number") or raw.get("phase") or f"{i + 1:02d}")[:6],
        icon=raw.get("icon"),
        tone=_card_tone(pen.theme, raw.get("tone"), i, is_accent=i == 0),
        card=CardText(
            heading=_first_text(raw, ("heading", "title", "label"), f"Phase {i + 1}"),
            text=_first_text(raw, ("text", "body", "description")),
            bullets=_read_bullets(raw, ("bullets", "points")),
        ),
    )


def _step_text_width(sizes: _StepSizes, w: int) -> int:
    return max(240_000, w - 2 * sizes.side_inset)


def _step_card_height(pen: SlidePen, step: ProcessStep, sizes: _StepSizes, w: int) -> int:
    inner_w = _step_text_width(sizes, w)
    body_font = pen.pt(sizes.body_font)
    h = sizes.bar + sizes.top_inset + sizes.bottom_inset + pen.emu(160_000)
    if step.date:
        h += pen.height([step.date], inner_w, sizes.date_font, bold=True) + pen.emu(70_000)
    h += pen.height([step.card.heading], inner_w, sizes.heading_font, bold=True) + pen.emu(110_000)
    if step.card.text:
        h += pen.height([step.card.text], inner_w, body_font) + pen.emu(80_000)
    if step.card.bullets:
        h += pen.height(step.card.bullets, max(200_000, inner_w - pen.emu(180_000)), body_font)
    return h


def _add_step_node(pen: SlidePen, i: int, step: ProcessStep, x: int, y: int, size: int) -> None:
    """Add the circle above the card, with the icon or the number of the step."""
    halo = pen.emu(55_000)
    pen.shapes.append(
        _ellipse_shape(
            pen.seq,
            f"StepHalo_{i}",
            x - halo,
            y - halo,
            size + 2 * halo,
            size + 2 * halo,
            fill=pen.theme.bg,
        )
    )
    fill = step.tone.color
    color = "FFFFFF" if contrast_ratio("FFFFFF", fill) >= contrast_ratio("0F172A", fill) else "0F172A"
    icon: list[str] = []
    if step.icon:
        pad = int(size * 0.24)
        icon = _icon_shapes(pen, f"StepIcon_{i}", step.icon, x + pad, y + pad, size - 2 * pad, color=color)
    number = [pen.heading(step.number, pen.pt(1350), color, align="ctr")]
    pen.shapes.append(
        _ellipse_shape(
            pen.seq,
            f"StepNode_{i}",
            x,
            y,
            size,
            size,
            fill=fill,
            fill_scheme=step.tone.scheme,
            paragraphs_xml=None if icon else number,
            theme=pen.theme,
        )
    )
    pen.shapes.extend(icon)


def _add_step_card(pen: SlidePen, i: int, step: ProcessStep, sizes: _StepSizes, box: Box) -> None:
    card, tone = step.card, step.tone
    pen.card(f"StepCard_{i}", box, radius=4500)
    bar = Box(box.x + pen.emu(75_000), box.y, max(80_000, box.w - pen.emu(150_000)), sizes.bar)
    pen.rect(f"StepBar_{i}", bar, tone.color, tone.scheme)
    inner_w = _step_text_width(sizes, box.w)
    headings, headings_h = _step_headings(pen, step, sizes, inner_w)
    room = box.h - sizes.bar - sizes.top_inset - sizes.bottom_inset - headings_h
    size = pen.fit(
        card.lines,
        max(200_000, inner_w - (pen.emu(160_000) if card.bullets else 0)),
        max(pen.emu(420_000), room),
        base=sizes.body_font,
        least=850,
        gap=5.5,
    )
    text = [pen.body(card.text, size, after=pen.pt(550), spacing=120_000)] if card.text else []
    bullets = pen.bullets(
        card.bullets, size, after=450, spacing=116_000, color=tone.color, scheme=tone.scheme
    )
    pen.text(
        f"StepBody_{i}",
        Box(box.x, box.y + sizes.bar, box.w, max(pen.emu(300_000), box.h - sizes.bar)),
        headings + text + bullets,
        insets=(sizes.side_inset, sizes.top_inset, sizes.side_inset, sizes.bottom_inset),
    )


def _step_headings(pen: SlidePen, step: ProcessStep, sizes: _StepSizes, w: int) -> tuple[list[str], int]:
    """The date and the heading of a step, and how high they are together."""
    paragraphs = []
    h = pen.emu(120_000)
    if step.date:
        color = ensure_contrast(step.tone.color, pen.theme.surface, min_ratio=4.6)
        scheme = step.tone.scheme if color == step.tone.color else None
        style = {"spc_aft": pen.pt(400), "scheme_slot": scheme}
        paragraphs.append(pen.heading(step.date.upper(), sizes.date_font, color, **style))
        h += pen.height([step.date], w, sizes.date_font, bold=True) + pen.emu(60_000)
    paragraphs.append(pen.heading(step.card.heading, sizes.heading_font, spc_aft=pen.pt(700)))
    h += pen.height([step.card.heading], w, sizes.heading_font, bold=True) + pen.emu(90_000)
    return paragraphs, h
