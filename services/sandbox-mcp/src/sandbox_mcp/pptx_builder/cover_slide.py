from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset
from sandbox_mcp.pptx_builder.pictures import _place_logo
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _slide_shell, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import contrast_ratio, ensure_contrast


def _cover_background(
    theme: DeckTheme,
    logo: BrandLogoAsset | None,
    seq,
    s,
    sw,
    sh,
    right_w,
    right_x,
    extra_rels: list[tuple[str, str]],
):
    stripe_clr = ensure_contrast(theme.accent, theme.cover_panel, 2.2)
    stripe_sch = "accent1" if stripe_clr == theme.accent else None
    rule_clr = ensure_contrast(theme.accent, theme.cover_bg, 2.2)
    rule_sch = "accent1" if rule_clr == theme.accent else None

    shapes: list[str] = [
        _rect_shape(seq, "CoverPanel", right_x, 0, right_w, sh, fill=theme.cover_panel),
        _rect_shape(
            seq,
            "CoverAccentStripe",
            right_x,
            0,
            _sc(72_000, s),
            sh,
            fill=stripe_clr,
            fill_scheme=stripe_sch,
            theme=theme,
        ),
        _rect_shape(
            seq,
            "CoverAccentCorner",
            sw - _sc(1_200_000, s),
            sh - _sc(1_200_000, s),
            _sc(1_200_000, s),
            _sc(1_200_000, s),
            fill=stripe_clr,
            fill_scheme=stripe_sch,
            theme=theme,
        ),
        _rect_shape(
            seq,
            "CoverAccentMask",
            sw - _sc(1_120_000, s),
            sh - _sc(1_120_000, s),
            _sc(1_200_000, s),
            _sc(1_200_000, s),
            fill=theme.cover_panel,
        ),
    ]
    logo_xml, _ = _place_logo(
        seq,
        logo,
        extra_rels,
        slide_w=sw,
        slide_h=sh,
        position=theme.logo_position,
        width_in=theme.logo_width_in * s,
        is_cover=True,
    )
    if logo_xml:
        shapes.append(logo_xml)
    return rule_clr, rule_sch, shapes


def build_cover_slide(
    *,
    title: str,
    subtitle: str,
    date_label: str,
    watermark: str,
    theme: DeckTheme,
    kicker: str = "EXECUTIVE PRESENTATION",
    logo: BrandLogoAsset | None = None,
    master_footer_boxes: tuple[tuple[int, int, int, int], ...] = (),
) -> tuple[str, list[tuple[str, str]]]:
    seq = _ShapeSeq()
    s = _canvas_scale(theme)
    sw, sh = theme.slide_w, theme.slide_h
    mx = max(_sc(457_200, s), int(sw * 0.052))
    right_w = int(sw * 0.28)
    right_x = sw - right_w
    left_w = max(_sc(3_500_000, s), right_x - mx - _sc(300_000, s))
    extra_rels: list[tuple[str, str]] = []
    title_clr = (
        "FFFFFF"
        if contrast_ratio("FFFFFF", theme.cover_bg) >= contrast_ratio("0F172A", theme.cover_bg)
        else "0F172A"
    )
    kicker_clr = ensure_contrast(theme.accent, theme.cover_bg, 4.5)
    rule_clr, rule_sch, shapes = _cover_background(theme, logo, seq, s, sw, sh, right_w, right_x, extra_rels)

    kicker_txt = (theme.brand_name or kicker).upper()
    cov_title_h = int(sh * 0.28)
    cov_title_sz = _estimate_fit_font_sz(
        [title],
        left_w,
        cov_title_h,
        base_sz=_fs(3800 if len(title) <= 44 else 3200, s),
        min_sz=_fs(2200, s),
        line_mult=1.14,
        extra_para_pt=0.0,
        bold=True,
    )
    meta_y = int(sh * 0.84)
    meta_h = _sc(600_000, s)
    if master_footer_boxes:
        pad = _sc(120_000, s)
        for mfx, mfy, mfw, mfh in master_footer_boxes:
            if (
                mx + _sc(120_000, s) < mfx + mfw + pad
                and mx + _sc(120_000, s) + left_w > mfx - pad
                and meta_y < mfy + mfh + pad
                and meta_y + meta_h > mfy - pad
            ):
                meta_y = min(meta_y, max(int(sh * 0.74), mfy - meta_h - pad))
    shapes.extend(
        [
            _text_shape(
                seq,
                "CoverKicker",
                mx + _sc(120_000, s),
                int(sh * 0.19),
                left_w,
                _sc(300_000, s),
                [
                    _para(
                        kicker_txt,
                        sz=_fs(1050, s),
                        color=kicker_clr,
                        bold=True,
                        parse_bold=False,
                        font=theme.heading_font,
                    )
                ],
            ),
            _text_shape(
                seq,
                "CoverTitle",
                mx + _sc(120_000, s),
                int(sh * 0.25),
                left_w,
                cov_title_h,
                [
                    _para(
                        title,
                        sz=cov_title_sz,
                        color=title_clr,
                        bold=True,
                        ln_spc_pct=112_000,
                        parse_bold=False,
                        font=theme.heading_font,
                    )
                ],
                anchor="t",
            ),
            _rect_shape(
                seq,
                "CoverRule",
                mx + _sc(120_000, s),
                int(sh * 0.55),
                _sc(1_100_000, s),
                _sc(48_000, s),
                fill=rule_clr,
                fill_scheme=rule_sch,
                theme=theme,
            ),
            _text_shape(
                seq,
                "CoverSubtitle",
                mx + _sc(120_000, s),
                int(sh * 0.58),
                left_w,
                int(sh * 0.16),
                [
                    _para(
                        subtitle or "Investment Committee Briefing",
                        sz=_fs(1600, s),
                        color=theme.cover_sub,
                        ln_spc_pct=128_000,
                        parse_bold=False,
                        font=theme.body_font,
                    )
                ],
            ),
            _text_shape(
                seq,
                "CoverMeta",
                mx + _sc(120_000, s),
                meta_y,
                left_w,
                meta_h,
                [
                    _para(
                        date_label,
                        sz=_fs(1100, s),
                        color=theme.cover_sub,
                        bold=True,
                        spc_aft=_fs(250, s),
                        parse_bold=False,
                        font=theme.heading_font,
                    ),
                    _para(
                        theme.footer_text or watermark,
                        sz=_fs(850, s),
                        color=theme.cover_meta,
                        parse_bold=False,
                        font=theme.body_font,
                    ),
                ],
            ),
        ]
    )
    return _slide_shell(shapes, bg_hex=theme.cover_bg), extra_rels
