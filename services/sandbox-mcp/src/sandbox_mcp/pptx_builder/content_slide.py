from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset, SlideImageAsset
from sandbox_mcp.pptx_builder.icons import PackIconContext
from sandbox_mcp.pptx_builder.pictures import _place_logo
from sandbox_mcp.pptx_builder.sections import _normalize_section
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _slide_shell, _text_shape
from sandbox_mcp.pptx_builder.slide_body import _render_slide_body_components
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _add_header(theme: DeckTheme, sec, seq, s, sh, mx, cw, hdr_rule_y, shapes: list[str], hdr_w) -> None:
    has_kicker = bool(sec["kicker"])
    has_sub = bool(sec["subtitle"])
    if has_kicker:
        shapes.append(
            _text_shape(
                seq,
                "Kicker",
                mx,
                int(sh * 0.024),
                hdr_w,
                _sc(210_000, s),
                [
                    _para(
                        sec["kicker"].upper(),
                        sz=_fs(950, s),
                        color=theme.accent,
                        bold=True,
                        parse_bold=False,
                        font=theme.heading_font,
                        scheme_slot="accent1",
                        theme=theme,
                    )
                ],
            )
        )
    title_y = int(sh * 0.052) if has_kicker else int(sh * 0.034)
    title_h = int(sh * 0.064) if has_sub else int(sh * 0.095)
    title_sz = _estimate_fit_font_sz(
        [sec["heading"]],
        hdr_w,
        title_h,
        base_sz=_fs(2300 if len(sec["heading"]) <= 58 else 2000, s),
        min_sz=_fs(1550, s),
        line_mult=1.12,
        extra_para_pt=0.0,
        bold=True,
    )
    shapes.append(
        _text_shape(
            seq,
            "SlideTitle",
            mx,
            title_y,
            hdr_w,
            title_h,
            [
                _para(
                    sec["heading"],
                    sz=title_sz,
                    color=theme.title,
                    bold=True,
                    parse_bold=False,
                    font=theme.heading_font,
                )
            ],
            anchor="ctr" if not has_sub else "t",
        )
    )
    if has_sub:
        sub_y = max(int(sh * 0.116), title_y + title_h + _sc(25_000, s))
        sub_h = max(_sc(280_000, s), hdr_rule_y - sub_y - _sc(45_000, s))
        sub_sz = _estimate_fit_font_sz(
            [sec["subtitle"]],
            hdr_w,
            sub_h,
            base_sz=_fs(1200, s),
            min_sz=_fs(950, s),
            line_mult=1.16,
            extra_para_pt=0.0,
        )
        shapes.append(
            _text_shape(
                seq,
                "SlideSubtitle",
                mx,
                sub_y,
                hdr_w,
                sub_h,
                [
                    _para(
                        sec["subtitle"], sz=sub_sz, color=theme.muted, parse_bold=False, font=theme.body_font
                    )
                ],
                anchor="t",
            )
        )
    shapes.append(_rect_shape(seq, "HeaderRule", mx, hdr_rule_y, cw, _sc(12_700, s), fill=theme.border))


def build_modern_content_slide(
    *,
    section: dict[str, Any],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    logo: BrandLogoAsset | None = None,
    slide_image: SlideImageAsset | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    pack_icon_ctx: PackIconContext | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build one standalone content slide, returning `(slide_xml, [(rel_id, media_rel_target), ...])`."""
    sec = _normalize_section(section)
    seq = _ShapeSeq()
    s = _canvas_scale(theme)
    extra_rels: list[tuple[str, str]] = []
    sw, sh = theme.slide_w, theme.slide_h
    mx = max(_sc(457_200, s), int(sw * 0.052))
    cw = sw - 2 * mx
    hdr_rule_y = int(sh * 0.169)
    body_top = int(sh * 0.190)
    body_bot = int(sh * 0.913)
    ftr_rule_y = int(sh * 0.927)
    ftr_text_y = int(sh * 0.935)

    shapes: list[str] = [
        _rect_shape(
            seq, "TopAccent", 0, 0, sw, _sc(54_000, s), fill=theme.accent, fill_scheme="accent1", theme=theme
        ),
    ]

    logo_xml, reserved_right = _place_logo(
        seq,
        logo,
        extra_rels,
        slide_w=sw,
        slide_h=sh,
        position=theme.logo_position,
        width_in=theme.logo_width_in * s,
        is_cover=False,
    )
    if logo_xml:
        shapes.append(logo_xml)
    hdr_w = max(_sc(2_500_000, s), cw - reserved_right)

    _add_header(theme, sec, seq, s, sh, mx, cw, hdr_rule_y, shapes, hdr_w)

    shapes.extend(
        _render_slide_body_components(
            seq,
            sec,
            box_x=mx,
            box_y=body_top,
            box_w=cw,
            box_h=max(_sc(1_000_000, s), body_bot - body_top),
            theme=theme,
            media_out=media_out,
            media_counter=media_counter,
            extra_rels=extra_rels,
            slide_image=slide_image,
            custom_fonts=custom_fonts,
            pack_icon_ctx=pack_icon_ctx,
            warnings=warnings,
        )
    )

    shapes.append(_rect_shape(seq, "FooterRule", mx, ftr_rule_y, cw, _sc(9_525, s), fill=theme.border))
    if theme.footer_text:
        left_footer = theme.footer_text
    else:
        left_footer = f"{deck_title}  ·  {watermark}" if watermark else deck_title
    shapes.append(
        _text_shape(
            seq,
            "FooterLeft",
            mx,
            ftr_text_y,
            cw - _sc(1_500_000, s),
            _sc(260_000, s),
            [
                _para(
                    left_footer[:130],
                    sz=_fs(850, s),
                    color=theme.footer,
                    parse_bold=False,
                    font=theme.body_font,
                )
            ],
            anchor="ctr",
        )
    )
    if total_slides > 0:
        shapes.append(
            _text_shape(
                seq,
                "FooterPage",
                sw - mx - _sc(1_400_000, s),
                ftr_text_y,
                _sc(1_400_000, s),
                _sc(260_000, s),
                [
                    _para(
                        f"{slide_num} / {total_slides}",
                        sz=_fs(850, s),
                        color=theme.muted,
                        bold=True,
                        align="r",
                        parse_bold=False,
                        font=theme.heading_font,
                    )
                ],
                anchor="ctr",
            )
        )

    bg_override = sec["override_bg"] or theme.bg
    return _slide_shell(shapes, bg_hex=bg_override), extra_rels
