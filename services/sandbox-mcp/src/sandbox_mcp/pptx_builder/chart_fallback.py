from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.number_format import _chart_number, _fmt_val
from sandbox_mcp.pptx_builder.shapes import _rect_shape
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen


def _add_simple_bar_chart(pen: SlidePen, chart: dict[str, Any], box: Box) -> None:
    """Pure DrawingML horizontal bar chart fallback when matplotlib is unavailable."""
    labels = [str(v) for v in (chart.get("labels") or [])][:8]
    series = list(chart.get("series") or [])
    values = [_chart_number(v) for v in (series[0].get("values") or [])[: len(labels)]] if series else []
    given = [v for v in values if v is not None]
    if not labels or not given:
        return
    pen.shapes.append(
        _rect_shape(
            pen.seq,
            "ChartCard",
            *box,
            fill=pen.theme.surface,
            border=pen.theme.border,
            rounded=True,
            radius_adj=3500,
        )
    )
    top = box.y + 140_000
    title = str(chart.get("title") or "").strip()
    if title:
        pen.text(
            "ChartTitle", Box(box.x + 160_000, top, box.w - 320_000, 300_000), [pen.heading(title, 1300)]
        )
        top += 340_000
    row_h = max(280_000, min(480_000, (box.bottom - 140_000 - top) // len(labels)))
    label_w = int(box.w * 0.28)
    lowest, highest = min(0.0, *given), max(0.0, *given)
    bars = _BarScale(
        left=box.x + 180_000 + label_w,
        width=int(box.w * 0.52),
        lowest=lowest,
        span=(highest - lowest) or 1.0,
    )
    for i, (label, value) in enumerate(zip(labels, values)):
        row = Box(box.x + 140_000, top + i * row_h, label_w, row_h)
        label_text = pen.note(label[:24], 1050, pen.theme.text, align="r")
        pen.text(f"BarLbl_{i}", row, [label_text], anchor="ctr")
        if value is not None:
            shown = _fmt_val(
                value, str(chart.get("value_prefix") or ""), str(chart.get("value_suffix") or "")
            )
            _add_bar(pen, i, value, shown, row, bars)


class _BarScale:
    def __init__(self, *, left: int, width: int, lowest: float, span: float) -> None:
        self.left = left
        self.width = width
        self.span = span
        self.zero = left + int(width * (-lowest / span))


def _add_bar(pen: SlidePen, i: int, value: float, shown: str, row: Box, bars: _BarScale) -> None:
    w = max(60_000, int(bars.width * (abs(value) / bars.span)))
    left = max(bars.left, bars.zero - w) if value < 0 else bars.zero
    pen.shapes.append(
        _rect_shape(
            pen.seq,
            f"Bar_{i}",
            left,
            row.y + int(row.h * 0.2),
            w,
            int(row.h * 0.6),
            fill=pen.theme.chart_palette[i % len(pen.theme.chart_palette)],
            rounded=True,
            radius_adj=12000,
        )
    )
    value_box = Box(max(bars.zero, left + w) + 40_000, row.y, 950_000, row.h)
    pen.text(f"BarVal_{i}", value_box, [pen.heading(shown, 1050)], anchor="ctr")
