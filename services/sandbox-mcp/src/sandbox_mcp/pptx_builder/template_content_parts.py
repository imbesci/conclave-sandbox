from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.footers import _choose_non_colliding_footer_span, _footer_rect_overlaps_any
from sandbox_mcp.pptx_builder.shapes import (
    _inherited_para,
    _para,
    _placeholder_shape,
    _rect_shape,
    _text_shape,
)
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_wrapped_lines
from sandbox_mcp.pptx_builder.theme_colors import _fs, _sc, _synthesize_theme_from_colors
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import contrast_ratio, is_dark_color
from sandbox_mcp.pptx_templates.layouts import LayoutSpec


def _effective_layout_theme(layout: LayoutSpec, theme: DeckTheme) -> DeckTheme:
    """Resolve effective slide theme from `layout`'s own slide master, `clrMapOvr`, and background (M5)."""
    lay_bg = layout.bg_hex or layout.resolve_scheme_hex("bg1")
    lay_tx1 = layout.resolve_scheme_hex("tx1")
    lay_tx2 = layout.resolve_scheme_hex("tx2")
    lay_bg2 = layout.resolve_scheme_hex("bg2")
    lay_acc = layout.clr_scheme.get("accent1") if layout.clr_scheme else None
    lay_accents = tuple(
        layout.clr_scheme[k]
        for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
        if k in layout.clr_scheme
    )
    needs_lay_theme = (
        (lay_bg is not None and lay_bg != theme.bg)
        or (lay_acc is not None and lay_acc != theme.accent and theme.use_scheme_clr)
        or (layout.major_font and layout.major_font != theme.heading_font and theme.use_scheme_clr)
    )
    if not needs_lay_theme:
        return theme

    eff_bg_use = lay_bg or theme.bg
    eff_dark_use = is_dark_color(eff_bg_use)
    eff_pri = (lay_tx2 or lay_tx1 or theme.table_hdr_bg) if not eff_dark_use else (lay_acc or theme.accent)
    ov_lay: dict[str, Any] = {
        "brand_name": theme.brand_name,
        "footer_text": theme.footer_text,
        "logo_position": theme.logo_position,
        "logo_width_in": theme.logo_width_in,
    }
    if lay_tx1 and contrast_ratio(lay_tx1, eff_bg_use) >= 4.5:
        ov_lay["title"] = lay_tx1
        ov_lay["text"] = (
            lay_tx2 if (eff_dark_use and lay_tx2 and contrast_ratio(lay_tx2, eff_bg_use) >= 4.5) else lay_tx1
        )
    if lay_bg2 and lay_bg2 != eff_bg_use and is_dark_color(lay_bg2) == eff_dark_use:
        ov_lay["surface"] = lay_bg2
    return _synthesize_theme_from_colors(
        name=theme.name,
        primary=eff_pri,
        accent=(lay_acc if (lay_acc and theme.use_scheme_clr) else theme.accent),
        bg=eff_bg_use,
        heading_font=(
            layout.major_font if (layout.major_font and theme.use_scheme_clr) else theme.heading_font
        ),
        body_font=(layout.minor_font if (layout.minor_font and theme.use_scheme_clr) else theme.body_font),
        mono_font=theme.mono_font,
        chart_palette=(lay_accents if (lay_accents and theme.use_scheme_clr) else theme.chart_palette),
        overrides=ov_lay,
        use_scheme_clr=theme.use_scheme_clr,
        slide_w=theme.slide_w,
        slide_h=theme.slide_h,
    )


def _synthesize_header(sec, seq, s, sh, shapes: list[str], eff_theme, mx, cw):
    has_kicker = bool(sec["kicker"])
    has_sub = bool(sec["subtitle"])
    hdr_cur_y = int(sh * 0.036)
    if has_kicker:
        k_h = _sc(220_000, s)
        shapes.append(
            _text_shape(
                seq,
                "Kicker",
                mx,
                hdr_cur_y,
                cw,
                k_h,
                [
                    _para(
                        sec["kicker"].upper(),
                        sz=_fs(950, s),
                        color=eff_theme.accent,
                        bold=True,
                        parse_bold=False,
                        font=eff_theme.heading_font,
                        scheme_slot="accent1",
                        theme=eff_theme,
                    )
                ],
            )
        )
        hdr_cur_y += k_h + _sc(35_000, s)
    max_title_h = int(sh * (0.088 if has_sub else 0.105))
    title_sz = _estimate_fit_font_sz(
        [sec["heading"]],
        cw,
        max_title_h,
        base_sz=_fs(2350 if len(sec["heading"]) <= 58 else 2050, s),
        min_sz=_fs(1550, s),
        line_mult=1.14,
        extra_para_pt=0.0,
        bold=True,
    )
    t_lines = _estimate_wrapped_lines(sec["heading"], cw, sz_hundredths=title_sz, bold=True)
    actual_title_h = min(
        max_title_h,
        max(_sc(420_000, s), round(t_lines * (title_sz / 100.0) * 1.18 * 12_700.0) + _sc(60_000, s)),
    )
    synth_title_box = (mx, hdr_cur_y, cw, actual_title_h)
    shapes.append(
        _text_shape(
            seq,
            "SlideTitle",
            mx,
            hdr_cur_y,
            cw,
            actual_title_h,
            [
                _para(
                    sec["heading"],
                    sz=title_sz,
                    color=eff_theme.title,
                    bold=True,
                    ln_spc_pct=112_000,
                    parse_bold=False,
                    font=eff_theme.heading_font,
                )
            ],
            anchor="t",
        )
    )
    hdr_cur_y += actual_title_h + _sc(35_000, s)
    if has_sub:
        sub_max_h = _sc(340_000, s)
        sub_sz = _estimate_fit_font_sz(
            [sec["subtitle"]],
            cw,
            sub_max_h,
            base_sz=_fs(1200, s),
            min_sz=_fs(950, s),
            line_mult=1.18,
            extra_para_pt=0.0,
        )
        s_lines = _estimate_wrapped_lines(sec["subtitle"], cw, sz_hundredths=sub_sz)
        actual_sub_h = min(
            sub_max_h,
            max(_sc(240_000, s), round(s_lines * (sub_sz / 100.0) * 1.22 * 12_700.0) + _sc(40_000, s)),
        )
        shapes.append(
            _text_shape(
                seq,
                "SlideSubtitle",
                mx,
                hdr_cur_y,
                cw,
                actual_sub_h,
                [
                    _para(
                        sec["subtitle"],
                        sz=sub_sz,
                        color=eff_theme.muted,
                        parse_bold=False,
                        font=eff_theme.body_font,
                    )
                ],
                anchor="t",
            )
        )
        hdr_cur_y += actual_sub_h + _sc(65_000, s)
    else:
        hdr_cur_y += _sc(55_000, s)
    return synth_title_box, hdr_cur_y


def _fill_two_columns(sec, seq, shapes: list[str], col_pairs) -> None:
    for ci in range(2):
        col = sec["columns"][ci]
        hdr_ph, bdy_ph = col_pairs[ci]
        chdr = str(col.get("heading") or col.get("title") or "").strip()
        ctxt = str(col.get("text") or col.get("body") or "").strip()
        c_paras: list[str] = []
        if hdr_ph is not None:
            if chdr:
                shapes.append(_placeholder_shape(seq, hdr_ph, [_inherited_para(chdr)], norm_autofit=True))
            if ctxt:
                c_paras.append(_inherited_para(ctxt, bold_lead=True))
            for b in col.get("bullets") or col.get("items") or []:
                bs = str(b).strip()
                if bs:
                    c_paras.append(_inherited_para(bs, bold_lead=True))
        else:
            if chdr:
                c_paras.append(_inherited_para(f"**{chdr}**", bold_lead=True))
            if ctxt:
                c_paras.append(_inherited_para(ctxt, bold_lead=True))
            for b in col.get("bullets") or col.get("items") or []:
                bs = str(b).strip()
                if bs:
                    c_paras.append(_inherited_para(bs, bold_lead=True, level=1 if chdr else 0))
        shapes.append(_placeholder_shape(seq, bdy_ph, c_paras, norm_autofit=True))


def _add_template_footer(
    layout: LayoutSpec,
    slide_num: int,
    total_slides: int,
    seq,
    s,
    sw,
    sh,
    shapes: list[str],
    sld_num_ph,
    eff_theme,
    mx,
    body_bottom_used,
    footer_lbl,
) -> None:
    ftr_h = _sc(240_000, s)
    fy = max(body_bottom_used + _sc(65_000, s), sh - _sc(420_000, s))
    has_right_master_ftr = False
    for mfx, mfy, mfw, mfh in layout.master_footer_boxes:
        if mfx + mfw // 2 >= sw // 2:
            has_right_master_ftr = True
        if mfy >= body_bottom_used + _sc(40_000, s) and mfy + ftr_h <= sh - _sc(40_000, s):
            fy = mfy
    if fy + ftr_h <= sh - _sc(40_000, s):
        pref_right = (
            sw
            - mx
            - (
                _sc(1_400_000, s)
                if (total_slides > 0 and sld_num_ph is None and not has_right_master_ftr)
                else 0
            )
        )
        span = _choose_non_colliding_footer_span(
            mx,
            pref_right,
            fy,
            ftr_h,
            sw=sw,
            mx=mx,
            master_footer_boxes=layout.master_footer_boxes,
            scale=s,
        )
        if span is not None:
            fx, fw, falgn = span
            shapes.append(
                _text_shape(
                    seq,
                    "BrandFooter",
                    fx,
                    fy,
                    fw,
                    ftr_h,
                    [
                        _para(
                            footer_lbl[:130],
                            sz=_fs(850, s),
                            color=eff_theme.footer,
                            align=falgn,
                            parse_bold=False,
                            font=eff_theme.body_font,
                        )
                    ],
                    anchor="ctr",
                )
            )
        if total_slides > 0 and sld_num_ph is None and not has_right_master_ftr:
            pg_x = sw - mx - _sc(1_300_000, s)
            pg_w = _sc(1_300_000, s)
            if not _footer_rect_overlaps_any(
                pg_x, fy, pg_w, ftr_h, layout.master_footer_boxes, _sc(120_000, s)
            ) and (span is None or span[0] + span[1] <= pg_x - _sc(100_000, s)):
                shapes.append(
                    _text_shape(
                        seq,
                        "FooterPage",
                        pg_x,
                        fy,
                        pg_w,
                        ftr_h,
                        [
                            _para(
                                f"{slide_num} / {total_slides}",
                                sz=_fs(850, s),
                                color=eff_theme.muted,
                                bold=True,
                                align="r",
                                parse_bold=False,
                                font=eff_theme.heading_font,
                            )
                        ],
                        anchor="ctr",
                    )
                )


def _add_kicker_pill(seq, s, shapes: list[str], eff_theme, mx, hdr_cur_y, pill_h) -> None:
    shapes.append(
        _rect_shape(
            seq,
            "HeaderAccentPill",
            mx,
            hdr_cur_y,
            _sc(720_000, s),
            pill_h,
            fill=eff_theme.accent,
            fill_scheme="accent1",
            theme=eff_theme,
        )
    )


def _add_subheading(sec, seq, shapes: list[str], eff_theme, bx, by, bw, sub_h, sub_sz) -> None:
    shapes.append(
        _text_shape(
            seq,
            "SlideSubtitle",
            bx,
            by,
            bw,
            sub_h,
            [
                _para(
                    sec["subtitle"],
                    sz=sub_sz,
                    color=eff_theme.muted,
                    parse_bold=False,
                    font=eff_theme.body_font,
                )
            ],
        )
    )
