from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.card_text import CardTone, _first_of
from sandbox_mcp.pptx_builder.colors import _infer_delta_tone, _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.icons import _icon_shapes
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.text_fit import _estimate_wrapped_lines


def _add_metrics(pen: SlidePen, metrics: list[dict[str, Any]], area: Box, *, are_all_there_is: bool) -> int:
    """Add the key figures, and return the height they take: all of it when nothing else is on the slide."""
    if not are_all_there_is:
        h = min(pen.emu(1_320_000), max(pen.emu(880_000), int(area.h * 0.27)))
        _add_kpi_strip(pen, metrics, area._replace(h=h))
        return h + pen.emu(195_000)
    if len(metrics) > 4:
        half = (len(metrics) + 1) // 2
        gap = pen.emu(200_000)
        h = max(pen.emu(750_000), (area.h - gap) // 2)
        _add_kpi_strip(pen, metrics[:half], area._replace(h=h))
        _add_kpi_strip(pen, metrics[half:], area._replace(y=area.y + h + gap, h=h))
    else:
        h = min(pen.emu(2_200_000), max(pen.emu(950_000), area.h))
        _add_kpi_strip(pen, metrics, area._replace(y=area.y + max(0, (area.h - h) // 2), h=h))
    return area.h


def _add_kpi_strip(pen: SlidePen, metrics: list[dict[str, Any]], area: Box) -> None:
    metrics = metrics[:4]
    gap = pen.emu(180_000)
    w = (area.w - gap * (len(metrics) - 1)) // len(metrics)
    for i, metric in enumerate(metrics):
        _add_kpi_card(pen, i, metric, Box(area.x + i * (w + gap), area.y, w, area.h))


def _add_kpi_card(pen: SlidePen, i: int, metric: dict[str, Any], box: Box) -> None:
    label = str(_first_of(metric, ("label", "title", "name")) or "Metric").upper()
    value = str(metric.get("value") if metric.get("value") is not None else "—")
    change = str(_first_of(metric, ("delta", "change", "subtext", "detail")) or "").strip()
    tone = _infer_delta_tone(change, metric.get("tone"))
    colors = CardTone(_tone_color(pen.theme, tone), _tone_scheme(pen.theme, tone))
    bar_h, bar_inset = pen.emu(46_000), pen.emu(110_000)
    pen.card(f"KpiCard_{i}", box, radius=5500)
    bar = Box(box.x + bar_inset, box.y, max(100_000, box.w - 2 * bar_inset), bar_h)
    pen.rect(f"KpiBar_{i}", bar, colors.color, colors.scheme)

    left, right = pen.emu(150_000), pen.emu(140_000)
    if metric.get("icon"):
        size = min(pen.emu(400_000), max(pen.emu(250_000), int(box.h * 0.28)))
        x = box.x + box.w - size - pen.emu(130_000)
        color = colors.icon_color(pen.theme)
        shapes = _icon_shapes(
            pen, f"KpiIcon_{i}", metric["icon"], x, box.y + pen.emu(120_000), size, color=color, badge=True
        )
        if shapes:
            pen.shapes.extend(shapes)
            right = size + pen.emu(190_000)
    paragraphs = _kpi_paragraphs(
        pen, label, value, change, tone, max(400_000, box.w - left - right), box.h - bar_h
    )
    pen.text(
        f"KpiText_{i}",
        Box(box.x, box.y + bar_h, box.w, max(200_000, box.h - bar_h)),
        paragraphs,
        insets=(left, pen.emu(95_000), right, pen.emu(95_000)),
        anchor="ctr",
    )


def _kpi_paragraphs(
    pen: SlidePen, label: str, value: str, change: str, tone: str | None, w: int, h: int
) -> list[str]:
    value_size = pen.fit(
        [value],
        w,
        max(int(h * 0.44), pen.emu(420_000)),
        base=2600 if len(value) <= 9 else (2200 if len(value) <= 13 else 1850),
        least=1350,
        line=1.12,
        bold=True,
    )
    paragraphs = [
        pen.heading(label, pen.pt(950), pen.theme.muted, spc_aft=pen.pt(550)),
        pen.heading(value, value_size, spc_aft=pen.pt(400) if change else 0),
    ]
    if change:
        size = pen.pt(1050)
        if _estimate_wrapped_lines(change, w, sz_hundredths=size) > 2:
            size = pen.pt(900)
        color = _tone_color(pen.theme, tone) if tone else pen.theme.muted
        paragraphs.append(pen.note(change, size, color, bold=bool(tone)))
    return paragraphs
