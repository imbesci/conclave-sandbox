from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.colors import _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.icons import PackIconContext, _emit_icon_shapes
from sandbox_mcp.pptx_builder.shapes import _ellipse_shape, _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import contrast_ratio, ensure_contrast


def _measure_step_cards(
    stages, s, bar_h, t_ins, b_ins, date_sz, hdr_sz, base_body_sz, needed_card_hs: list[int], inner_w
) -> None:
    for st in stages:
        date_lbl = str(st.get("date") or st.get("timeframe") or st.get("timing") or "").strip()
        hdr = str(st.get("heading") or st.get("title") or st.get("label") or "Phase").strip()
        desc = str(st.get("text") or st.get("body") or st.get("description") or "").strip()
        raw_b = st.get("bullets") or st.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []
        est = bar_h + t_ins + b_ins + _sc(160_000, s)
        if date_lbl:
            est += _estimate_text_block_h_emu([date_lbl], inner_w, sz_hundredths=date_sz, bold=True) + _sc(
                70_000, s
            )
        est += _estimate_text_block_h_emu([hdr], inner_w, sz_hundredths=hdr_sz, bold=True) + _sc(110_000, s)
        if desc:
            est += _estimate_text_block_h_emu([desc], inner_w, sz_hundredths=base_body_sz) + _sc(80_000, s)
        if bullets:
            est += _estimate_text_block_h_emu(
                bullets, max(200_000, inner_w - _sc(180_000, s)), sz_hundredths=base_body_sz
            )
        needed_card_hs.append(est)


def _add_track(
    seq: _ShapeSeq, x: int, theme: DeckTheme, s, n, gap, col_w, track_y, shapes: list[str]
) -> None:
    if n > 1:
        first_cx = x + col_w // 2
        last_cx = x + (n - 1) * (col_w + gap) + col_w // 2
        shapes.append(
            _rect_shape(
                seq,
                "ProcessTrack",
                first_cx,
                track_y,
                max(100_000, last_cx - first_cx),
                _sc(32_000, s),
                fill=theme.border,
            )
        )


def _add_step_card(
    seq: _ShapeSeq, theme: DeckTheme, s, col_w, card_h, card_y, shapes: list[str], i, cx
) -> None:
    shapes.append(
        _rect_shape(
            seq,
            f"StepCard_{i}",
            cx,
            card_y,
            col_w,
            card_h,
            fill=theme.surface,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=4500,
        )
    )


def _step_heading_paragraphs(
    theme: DeckTheme, s, date_sz, hdr_sz, inner_w, date_lbl, hdr, tone_clr, tone_sch
):
    paras: list[str] = []
    hdr_used_h = _sc(120_000, s)
    if date_lbl:
        date_clr = ensure_contrast(tone_clr, theme.surface, min_ratio=4.6)
        date_sch = tone_sch if date_clr == tone_clr else None
        paras.append(
            _para(
                date_lbl.upper(),
                sz=date_sz,
                color=date_clr,
                bold=True,
                spc_aft=_fs(400, s),
                parse_bold=False,
                font=theme.heading_font,
                scheme_slot=date_sch,
                theme=theme,
            )
        )
        hdr_used_h += _estimate_text_block_h_emu([date_lbl], inner_w, sz_hundredths=date_sz, bold=True) + _sc(
            60_000, s
        )
    paras.append(
        _para(
            hdr,
            sz=hdr_sz,
            color=theme.title,
            bold=True,
            spc_aft=_fs(700, s),
            parse_bold=False,
            font=theme.heading_font,
        )
    )
    hdr_used_h += _estimate_text_block_h_emu([hdr], inner_w, sz_hundredths=hdr_sz, bold=True) + _sc(90_000, s)
    return paras, hdr_used_h


def _add_step_bullets(theme: DeckTheme, s, bullets, tone_clr, tone_sch, paras: list[str], fit_sz) -> None:
    for b in bullets:
        paras.append(
            _para(
                b,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(450, s),
                ln_spc_pct=116_000,
                bullet_color=tone_clr,
                bullet_scheme=tone_sch,
                font=theme.body_font,
                theme=theme,
            )
        )


def _render_process_steps(
    seq: _ShapeSeq,
    steps: list[dict[str, Any]],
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
    """Render a 2–5 stage horizontal executive process or milestone timeline with dynamic card sizing
    and vertical visual centering (eliminating empty vertical voids on concise agenda/milestone slides)."""
    stages = steps[:5]
    if not stages:
        return []
    s = _canvas_scale(theme)
    n = len(stages)
    gap = _sc(175_000, s)
    col_w = (w - gap * (n - 1)) // n
    node_sz = _sc(560_000, s)
    halo_pad = _sc(55_000, s)
    node_gap = _sc(210_000, s)
    bar_h = _sc(48_000, s)
    l_ins = _sc(145_000, s)
    r_ins = _sc(145_000, s)
    t_ins = _sc(145_000, s)
    b_ins = _sc(135_000, s)
    date_sz = _fs(900, s)
    hdr_sz = _fs(1300 if n <= 4 else 1200, s)
    base_body_sz = _fs(1150 if n <= 4 else 1050, s)

    max_card_avail = max(_sc(1_200_000, s), h - node_sz - node_gap - _sc(120_000, s))
    needed_card_hs: list[int] = []
    inner_w = max(240_000, col_w - l_ins - r_ins)
    _measure_step_cards(
        stages, s, bar_h, t_ins, b_ins, date_sz, hdr_sz, base_body_sz, needed_card_hs, inner_w
    )

    tallest_need = max(needed_card_hs, default=max_card_avail)
    card_h = max(int(max_card_avail * 0.44), min(max_card_avail, tallest_need + _sc(220_000, s)))
    total_assembly_h = node_sz + node_gap + card_h
    top_pad = max(_sc(40_000, s), (h - total_assembly_h) // 2)
    node_y = y + top_pad
    track_y = node_y + node_sz // 2 - _sc(16_000, s)
    card_y = node_y + node_sz + node_gap
    shapes: list[str] = []

    _add_track(seq, x, theme, s, n, gap, col_w, track_y, shapes)

    for i, st in enumerate(stages):
        cx = x + i * (col_w + gap)
        center_x = cx + col_w // 2
        node_x = center_x - node_sz // 2
        tone_clr = (
            _tone_color(theme, st.get("tone"))
            if st.get("tone")
            else (theme.accent if i == 0 else theme.chart_palette[i % len(theme.chart_palette)])
        )
        tone_sch = _tone_scheme(theme, st.get("tone")) if (st.get("tone") or i == 0) else None
        raw_icon = st.get("icon")
        num_lbl = str(st.get("number") or st.get("phase") or f"{i + 1:02d}")[:6]
        date_lbl = str(st.get("date") or st.get("timeframe") or st.get("timing") or "").strip()
        hdr = str(st.get("heading") or st.get("title") or st.get("label") or f"Phase {i + 1}").strip()
        desc = str(st.get("text") or st.get("body") or st.get("description") or "").strip()
        raw_b = st.get("bullets") or st.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []

        shapes.append(
            _ellipse_shape(
                seq,
                f"StepHalo_{i}",
                node_x - halo_pad,
                node_y - halo_pad,
                node_sz + 2 * halo_pad,
                node_sz + 2 * halo_pad,
                fill=theme.bg,
            )
        )

        node_fg = (
            "FFFFFF" if contrast_ratio("FFFFFF", tone_clr) >= contrast_ratio("0F172A", tone_clr) else "0F172A"
        )
        ic_pad = int(node_sz * 0.24)
        ic_shapes = (
            _emit_icon_shapes(
                seq,
                raw_icon,
                node_x + ic_pad,
                node_y + ic_pad,
                node_sz - 2 * ic_pad,
                color=node_fg,
                name_prefix=f"StepIcon_{i}",
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
            if raw_icon
            else []
        )
        if ic_shapes:
            shapes.append(
                _ellipse_shape(
                    seq,
                    f"StepNode_{i}",
                    node_x,
                    node_y,
                    node_sz,
                    node_sz,
                    fill=tone_clr,
                    fill_scheme=tone_sch,
                    theme=theme,
                )
            )
            shapes.extend(ic_shapes)
        else:
            shapes.append(
                _ellipse_shape(
                    seq,
                    f"StepNode_{i}",
                    node_x,
                    node_y,
                    node_sz,
                    node_sz,
                    fill=tone_clr,
                    fill_scheme=tone_sch,
                    paragraphs_xml=[
                        _para(
                            num_lbl,
                            sz=_fs(1350, s),
                            color=node_fg,
                            bold=True,
                            align="ctr",
                            parse_bold=False,
                            font=theme.heading_font,
                        )
                    ],
                    theme=theme,
                )
            )

        _add_step_card(seq, theme, s, col_w, card_h, card_y, shapes, i, cx)
        shapes.append(
            _rect_shape(
                seq,
                f"StepBar_{i}",
                cx + _sc(75_000, s),
                card_y,
                max(80_000, col_w - _sc(150_000, s)),
                bar_h,
                fill=tone_clr,
                fill_scheme=tone_sch,
                theme=theme,
            )
        )

        paras, hdr_used_h = _step_heading_paragraphs(
            theme, s, date_sz, hdr_sz, inner_w, date_lbl, hdr, tone_clr, tone_sch
        )

        fit_sz = _estimate_fit_font_sz(
            ([desc] if desc else []) + bullets,
            max(200_000, inner_w - (_sc(160_000, s) if bullets else 0)),
            max(_sc(420_000, s), card_h - bar_h - t_ins - b_ins - hdr_used_h),
            base_sz=base_body_sz,
            min_sz=_fs(850, s),
            extra_para_pt=5.5 * s,
        )
        if desc:
            paras.append(
                _para(
                    desc,
                    sz=fit_sz,
                    color=theme.text,
                    bold_color=theme.title,
                    spc_aft=_fs(550, s),
                    ln_spc_pct=120_000,
                    font=theme.body_font,
                )
            )
        _add_step_bullets(theme, s, bullets, tone_clr, tone_sch, paras, fit_sz)

        shapes.append(
            _text_shape(
                seq,
                f"StepBody_{i}",
                cx,
                card_y + bar_h,
                col_w,
                max(_sc(300_000, s), card_h - bar_h),
                paras,
                l_ins=l_ins,
                r_ins=r_ins,
                t_ins=t_ins,
                b_ins=b_ins,
                anchor="t",
            )
        )
    return shapes
