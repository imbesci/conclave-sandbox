from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.colors import _infer_delta_tone, _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.icons import PackIconContext, _emit_icon_shapes
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_wrapped_lines
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _render_kpi_strip(
    seq: _ShapeSeq,
    metrics: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
    *,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    cards = metrics[:4]
    if not cards:
        return []
    s = _canvas_scale(theme)
    gap = _sc(180_000, s)
    n = len(cards)
    card_w = (w - gap * (n - 1)) // n
    bar_h = _sc(46_000, s)
    bar_ins = _sc(110_000, s)
    shapes: list[str] = []
    for i, m in enumerate(cards):
        cx = x + i * (card_w + gap)
        lbl = str(m.get("label") or m.get("title") or m.get("name") or "Metric").upper()
        val = str(m.get("value") if m.get("value") is not None else "—")
        delta = str(m.get("delta") or m.get("change") or m.get("subtext") or m.get("detail") or "").strip()
        tone = _infer_delta_tone(delta, m.get("tone"))
        bar_clr = _tone_color(theme, tone)
        bar_sch = _tone_scheme(theme, tone)
        raw_icon = m.get("icon")

        shapes.append(
            _rect_shape(
                seq,
                f"KpiCard_{i}",
                cx,
                y,
                card_w,
                h,
                fill=theme.surface,
                border=theme.border,
                border_w=_sc(9525, s),
                rounded=True,
                radius_adj=5500,
            )
        )
        shapes.append(
            _rect_shape(
                seq,
                f"KpiBar_{i}",
                cx + bar_ins,
                y,
                max(100_000, card_w - 2 * bar_ins),
                bar_h,
                fill=bar_clr,
                fill_scheme=bar_sch,
                theme=theme,
            )
        )

        l_ins = _sc(150_000, s)
        r_ins = _sc(140_000, s)
        if raw_icon:
            ic_sz = min(_sc(400_000, s), max(_sc(250_000, s), int(h * 0.28)))
            ic_x = cx + card_w - ic_sz - _sc(130_000, s)
            ic_y = y + _sc(120_000, s)
            ic_clr = f"scheme:{bar_sch}" if (bar_sch and theme.use_scheme_clr) else bar_clr
            ic_shapes = _emit_icon_shapes(
                seq,
                raw_icon,
                ic_x,
                ic_y,
                ic_sz,
                color=ic_clr,
                badge_fill=theme.accent_soft,
                name_prefix=f"KpiIcon_{i}",
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
            if ic_shapes:
                shapes.extend(ic_shapes)
                r_ins = ic_sz + _sc(190_000, s)

        text_w = max(400_000, card_w - l_ins - r_ins)
        base_val_sz = _fs(2600 if len(val) <= 9 else (2200 if len(val) <= 13 else 1850), s)
        val_sz = _estimate_fit_font_sz(
            [val],
            text_w,
            max(int((h - bar_h) * 0.44), _sc(420_000, s)),
            base_sz=base_val_sz,
            min_sz=_fs(1350, s),
            line_mult=1.12,
            extra_para_pt=0.0,
            bold=True,
        )
        lbl_sz = _fs(950, s)
        delta_sz = _fs(1050, s)
        if delta and _estimate_wrapped_lines(delta, text_w, sz_hundredths=delta_sz) > 2:
            delta_sz = _fs(900, s)
        paras = [
            _para(
                lbl,
                sz=lbl_sz,
                color=theme.muted,
                bold=True,
                spc_aft=_fs(550, s),
                parse_bold=False,
                font=theme.heading_font,
            ),
            _para(
                val,
                sz=val_sz,
                color=theme.title,
                bold=True,
                spc_aft=_fs(400, s) if delta else 0,
                parse_bold=False,
                font=theme.heading_font,
            ),
        ]
        if delta:
            d_clr = _tone_color(theme, tone) if tone else theme.muted
            paras.append(
                _para(
                    delta, sz=delta_sz, color=d_clr, bold=bool(tone), parse_bold=False, font=theme.body_font
                )
            )
        shapes.append(
            _text_shape(
                seq,
                f"KpiText_{i}",
                cx,
                y + bar_h,
                card_w,
                max(200_000, h - bar_h),
                paras,
                l_ins=l_ins,
                r_ins=r_ins,
                t_ins=_sc(95_000, s),
                b_ins=_sc(95_000, s),
                anchor="ctr",
            )
        )
    return shapes
