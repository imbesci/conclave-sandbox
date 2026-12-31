from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset
from sandbox_mcp.pptx_builder.footers import _choose_non_colliding_footer_span
from sandbox_mcp.pptx_builder.pictures import _place_logo
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _slide_shell, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import contrast_ratio, ensure_contrast


def _divider_shapes(
    section_num: int, heading: str, theme: DeckTheme, logo: BrandLogoAsset | None, seq, s, sw, sh
):
    mx = max(_sc(457_200, s), int(sw * 0.052))
    extra_rels: list[tuple[str, str]] = []
    title_clr = (
        "FFFFFF"
        if contrast_ratio("FFFFFF", theme.cover_bg) >= contrast_ratio("0F172A", theme.cover_bg)
        else "0F172A"
    )
    num_clr = ensure_contrast(theme.accent, theme.cover_bg, 4.5)
    stripe_clr = ensure_contrast(theme.accent, theme.cover_bg, 2.2)
    stripe_sch = "accent1" if stripe_clr == theme.accent else None
    sec_w = sw - mx - _sc(600_000, s)
    sec_title_h = int(sh * 0.19)
    sec_title_sz = _estimate_fit_font_sz(
        [heading],
        sec_w,
        sec_title_h,
        base_sz=_fs(3400, s),
        min_sz=_fs(2000, s),
        line_mult=1.14,
        extra_para_pt=0.0,
        bold=True,
    )

    shapes = [
        _rect_shape(
            seq,
            "SecLeftStripe",
            0,
            0,
            _sc(140_000, s),
            sh,
            fill=stripe_clr,
            fill_scheme=stripe_sch,
            theme=theme,
        ),
        _text_shape(
            seq,
            "SecNum",
            mx + _sc(200_000, s),
            int(sh * 0.27),
            _sc(2_000_000, s),
            _sc(700_000, s),
            [
                _para(
                    f"{section_num:02d}",
                    sz=_fs(4400, s),
                    color=num_clr,
                    bold=True,
                    parse_bold=False,
                    font=theme.heading_font,
                )
            ],
        ),
        _text_shape(
            seq,
            "SecTitle",
            mx + _sc(200_000, s),
            int(sh * 0.39),
            sec_w,
            sec_title_h,
            [
                _para(
                    heading,
                    sz=sec_title_sz,
                    color=title_clr,
                    bold=True,
                    ln_spc_pct=112_000,
                    parse_bold=False,
                    font=theme.heading_font,
                )
            ],
        ),
        _rect_shape(
            seq,
            "SecRule",
            mx + _sc(200_000, s),
            int(sh * 0.59),
            _sc(1_100_000, s),
            _sc(44_000, s),
            fill=stripe_clr,
            fill_scheme=stripe_sch,
            theme=theme,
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
    return mx, extra_rels, shapes


def build_section_divider_slide(
    *,
    section_num: int,
    heading: str,
    subtitle: str,
    watermark: str,
    theme: DeckTheme,
    logo: BrandLogoAsset | None = None,
    master_footer_boxes: tuple[tuple[int, int, int, int], ...] = (),
) -> tuple[str, list[tuple[str, str]]]:
    seq = _ShapeSeq()
    s = _canvas_scale(theme)
    sw, sh = theme.slide_w, theme.slide_h
    mx, extra_rels, shapes = _divider_shapes(section_num, heading, theme, logo, seq, s, sw, sh)
    if subtitle:
        shapes.append(
            _text_shape(
                seq,
                "SecSub",
                mx + _sc(200_000, s),
                int(sh * 0.62),
                sw - mx - _sc(800_000, s),
                _sc(900_000, s),
                [
                    _para(
                        subtitle,
                        sz=_fs(1500, s),
                        color=theme.cover_sub,
                        ln_spc_pct=125_000,
                        parse_bold=False,
                        font=theme.body_font,
                    )
                ],
            )
        )
    footer_lbl = theme.footer_text or watermark
    if footer_lbl:
        ftr_y = int(sh * 0.90)
        ftr_h = _sc(320_000, s)
        span = _choose_non_colliding_footer_span(
            mx + _sc(200_000, s),
            sw - _sc(600_000, s),
            ftr_y,
            ftr_h,
            sw=sw,
            mx=mx,
            master_footer_boxes=master_footer_boxes,
            scale=s,
        )
        if span is not None:
            ftr_x, ftr_w, ftr_algn = span
            shapes.append(
                _text_shape(
                    seq,
                    "SecFooter",
                    ftr_x,
                    ftr_y,
                    ftr_w,
                    ftr_h,
                    [
                        _para(
                            footer_lbl,
                            sz=_fs(850, s),
                            color=theme.cover_meta,
                            align=ftr_algn,
                            parse_bold=False,
                            font=theme.body_font,
                        )
                    ],
                )
            )
    return _slide_shell(shapes, bg_hex=theme.cover_bg), extra_rels
