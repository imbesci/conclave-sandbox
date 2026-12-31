from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.number_format import _chart_number, _fmt_val
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _render_vector_fallback_chart(
    seq: _ShapeSeq,
    chart: dict[str, Any],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
) -> list[str]:
    """Pure DrawingML horizontal bar chart fallback when matplotlib is unavailable."""
    labels = [str(v) for v in (chart.get("labels") or [])][:8]
    raw_s = list(chart.get("series") or [])
    vals = [_chart_number(v) for v in (raw_s[0].get("values") or [])[: len(labels)]] if raw_s else []
    given = [v for v in vals if v is not None]
    if not labels or not given:
        return []
    prefix = str(chart.get("value_prefix") or "")
    suffix = str(chart.get("value_suffix") or "")
    lo, hi = min(0.0, *given), max(0.0, *given)
    span = (hi - lo) or 1.0
    shapes = [
        _rect_shape(
            seq,
            "ChartCard",
            x,
            y,
            w,
            h,
            fill=theme.surface,
            border=theme.border,
            rounded=True,
            radius_adj=3500,
        )
    ]
    cur_y = y + 140_000
    ctitle = str(chart.get("title") or "").strip()
    if ctitle:
        shapes.append(
            _text_shape(
                seq,
                "ChartTitle",
                x + 160_000,
                cur_y,
                w - 320_000,
                300_000,
                [
                    _para(
                        ctitle,
                        sz=1300,
                        color=theme.title,
                        bold=True,
                        parse_bold=False,
                        font=theme.heading_font,
                    )
                ],
            )
        )
        cur_y += 340_000
    row_h = max(280_000, min(480_000, (y + h - 140_000 - cur_y) // len(labels)))
    lbl_w = int(w * 0.28)
    bar_max_w = int(w * 0.52)
    for i, (lbl, v) in enumerate(zip(labels, vals)):
        ry = cur_y + i * row_h
        shapes.append(
            _text_shape(
                seq,
                f"BarLbl_{i}",
                x + 140_000,
                ry,
                lbl_w,
                row_h,
                [
                    _para(
                        lbl[:24], sz=1050, color=theme.text, align="r", parse_bold=False, font=theme.body_font
                    )
                ],
                anchor="ctr",
            )
        )
        if v is None:
            continue
        bw = max(60_000, int(bar_max_w * (abs(v) / span)))
        zero = x + 180_000 + lbl_w + int(bar_max_w * (-lo / span))
        left = max(x + 180_000 + lbl_w, zero - bw) if v < 0 else zero
        shapes.append(
            _rect_shape(
                seq,
                f"Bar_{i}",
                left,
                ry + int(row_h * 0.2),
                bw,
                int(row_h * 0.6),
                fill=theme.chart_palette[i % len(theme.chart_palette)],
                rounded=True,
                radius_adj=12000,
            )
        )
        shapes.append(
            _text_shape(
                seq,
                f"BarVal_{i}",
                max(zero, left + bw) + 40_000,
                ry,
                950_000,
                row_h,
                [
                    _para(
                        _fmt_val(v, prefix, suffix),
                        sz=1050,
                        color=theme.title,
                        bold=True,
                        parse_bold=False,
                        font=theme.heading_font,
                    )
                ],
                anchor="ctr",
            )
        )
    return shapes
