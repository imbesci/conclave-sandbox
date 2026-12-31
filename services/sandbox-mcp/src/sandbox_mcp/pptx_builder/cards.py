from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.colors import _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.icons import PackIconContext, _emit_icon_shapes
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _measure_card_heights(cols, s, col_w, l_ins, r_ins, bar_h, needed_heights: list[int]) -> None:
    for col in cols:
        hdr = str(col.get("heading") or col.get("title") or col.get("name") or "Column").strip()
        body_txt = str(col.get("text") or col.get("body") or col.get("summary") or "").strip()
        raw_b = col.get("bullets") or col.get("items") or col.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []
        all_lines = ([body_txt] if body_txt else []) + bullets
        base_b_sz = _fs(1250 if len(bullets) <= 5 else 1150, s)
        hdr_h_est = (
            _sc(640_000, s)
            if col.get("icon")
            else (
                _estimate_text_block_h_emu(
                    [hdr], col_w - l_ins - r_ins, sz_hundredths=_fs(1450, s), bold=True
                )
                + _sc(240_000, s)
            )
        )
        body_h_est = _estimate_text_block_h_emu(
            all_lines,
            max(300_000, col_w - l_ins - r_ins - _sc(220_000, s)),
            sz_hundredths=base_b_sz,
            line_mult=1.24,
            spc_aft_hundredths=_fs(650, s),
        )
        needed_heights.append(bar_h + hdr_h_est + body_h_est + _sc(420_000, s))


def _add_card_background(
    seq: _ShapeSeq, theme: DeckTheme, s, col_w, eff_h, y_off, shapes: list[str], i, cx
) -> None:
    shapes.append(
        _rect_shape(
            seq,
            f"ColCard_{i}",
            cx,
            y_off,
            col_w,
            eff_h,
            fill=theme.surface,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=4000,
        )
    )


def _add_card_bullets(theme: DeckTheme, s, tone_clr, tone_sch, bullets, paras: list[str], b_sz) -> None:
    for b in bullets:
        paras.append(
            _para(
                b,
                sz=b_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(600, s),
                ln_spc_pct=118_000,
                bullet_color=tone_clr,
                bullet_scheme=tone_sch,
                font=theme.body_font,
                theme=theme,
            )
        )


def _render_column_cards(
    seq: _ShapeSeq,
    columns: list[dict[str, Any]],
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
    cols = columns[:3]
    if not cols:
        return []
    s = _canvas_scale(theme)
    gap = _sc(220_000, s)
    n = len(cols)
    col_w = (w - gap * (n - 1)) // n
    l_ins = _sc(185_000, s)
    r_ins = _sc(175_000, s)
    bar_h = _sc(50_000, s)
    ic_sz = _sc(400_000, s)

    needed_heights: list[int] = []
    _measure_card_heights(cols, s, col_w, l_ins, r_ins, bar_h, needed_heights)

    tallest_need = max(needed_heights, default=h)
    eff_h = h if tallest_need >= int(h * 0.78) else max(int(h * 0.56), min(h, tallest_need + _sc(240_000, s)))
    y_off = y + max(0, (h - eff_h) // 2)

    shapes: list[str] = []
    for i, col in enumerate(cols):
        cx = x + i * (col_w + gap)
        hdr = str(col.get("heading") or col.get("title") or col.get("name") or f"Column {i + 1}").strip()
        tone_clr = (
            _tone_color(theme, col.get("tone"))
            if col.get("tone")
            else (theme.accent if i == 0 else theme.chart_palette[i % len(theme.chart_palette)])
        )
        tone_sch = _tone_scheme(theme, col.get("tone")) if (col.get("tone") or i == 0) else None
        body_txt = str(col.get("text") or col.get("body") or col.get("summary") or "").strip()
        raw_b = col.get("bullets") or col.get("items") or col.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []
        raw_icon = col.get("icon")

        _add_card_background(seq, theme, s, col_w, eff_h, y_off, shapes, i, cx)
        shapes.append(
            _rect_shape(
                seq,
                f"ColAccent_{i}",
                cx + _sc(95_000, s),
                y_off,
                max(100_000, col_w - _sc(190_000, s)),
                bar_h,
                fill=tone_clr,
                fill_scheme=tone_sch,
                theme=theme,
            )
        )

        body_top_y = y_off + bar_h + _sc(10_000, s)
        ic_clr = f"scheme:{tone_sch}" if (tone_sch and theme.use_scheme_clr) else tone_clr
        ic_shapes = (
            _emit_icon_shapes(
                seq,
                raw_icon,
                cx + _sc(170_000, s),
                y_off + _sc(155_000, s),
                ic_sz,
                color=ic_clr,
                badge_fill=theme.accent_soft,
                name_prefix=f"ColIcon_{i}",
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
            if raw_icon
            else []
        )
        hdr_sz = _fs(1450, s)
        if ic_shapes:
            shapes.extend(ic_shapes)
            hdr_w = max(400_000, col_w - _sc(340_000, s) - ic_sz - _sc(120_000, s))
            hdr_sz = _estimate_fit_font_sz(
                [hdr], hdr_w, _sc(430_000, s), base_sz=hdr_sz, min_sz=_fs(1150, s), bold=True
            )
            shapes.append(
                _text_shape(
                    seq,
                    f"ColHdr_{i}",
                    cx + _sc(170_000, s) + ic_sz + _sc(120_000, s),
                    y_off + _sc(145_000, s),
                    hdr_w,
                    _sc(430_000, s),
                    [
                        _para(
                            hdr,
                            sz=hdr_sz,
                            color=theme.title,
                            bold=True,
                            parse_bold=False,
                            font=theme.heading_font,
                        )
                    ],
                    anchor="ctr",
                )
            )
            body_top_y = y_off + _sc(630_000, s)
            paras: list[str] = []
        else:
            paras = [
                _para(
                    hdr,
                    sz=hdr_sz,
                    color=theme.title,
                    bold=True,
                    spc_aft=_fs(850, s),
                    parse_bold=False,
                    font=theme.heading_font,
                )
            ]

        all_lines = ([body_txt] if body_txt else []) + bullets
        hdr_reserve = (
            0
            if ic_shapes
            else (
                _estimate_text_block_h_emu([hdr], col_w - l_ins - r_ins, sz_hundredths=hdr_sz, bold=True)
                + _sc(220_000, s)
            )
        )
        body_avail_h = max(_sc(600_000, s), (y_off + eff_h) - body_top_y - hdr_reserve - _sc(220_000, s))
        b_sz = _estimate_fit_font_sz(
            all_lines,
            max(300_000, col_w - l_ins - r_ins - _sc(210_000, s)),
            body_avail_h,
            base_sz=_fs(1250 if len(bullets) <= 5 else 1150, s),
            min_sz=_fs(900, s),
            extra_para_pt=6.5 * s,
        )
        if body_txt:
            paras.append(
                _para(
                    body_txt,
                    sz=b_sz,
                    color=theme.text,
                    bold_color=theme.title,
                    spc_aft=_fs(750, s),
                    ln_spc_pct=122_000,
                    font=theme.body_font,
                )
            )
        _add_card_bullets(theme, s, tone_clr, tone_sch, bullets, paras, b_sz)
        shapes.append(
            _text_shape(
                seq,
                f"ColBody_{i}",
                cx,
                body_top_y,
                col_w,
                max(_sc(300_000, s), (y_off + eff_h) - body_top_y),
                paras,
                l_ins=l_ins,
                r_ins=r_ins,
                t_ins=_sc(140_000, s) if not ic_shapes else _sc(60_000, s),
                b_ins=_sc(125_000, s),
                anchor="t",
            )
        )
    return shapes
