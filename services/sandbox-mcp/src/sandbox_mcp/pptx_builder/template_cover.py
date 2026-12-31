from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset
from sandbox_mcp.pptx_builder.cover_slide import build_cover_slide
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide
from sandbox_mcp.pptx_builder.pictures import _place_logo
from sandbox_mcp.pptx_builder.shapes import _inherited_para, _placeholder_shape, _ShapeSeq, _slide_shell
from sandbox_mcp.pptx_builder.template_text import _safe_placeholder_footer_sz, _safe_placeholder_title_sz
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.layouts import LayoutSpec


def build_template_cover_slide(
    *,
    layout: LayoutSpec,
    title: str,
    subtitle: str,
    date_label: str,
    watermark: str,
    theme: DeckTheme,
    kicker: str = "EXECUTIVE PRESENTATION",
    logo: BrandLogoAsset | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build a cover slide bound natively to the corporate template's Cover / Title Slide layout."""
    title_ph = layout.find_placeholder("ctrTitle", "title")
    sub_ph = layout.find_placeholder("subTitle", "body", "obj")
    dt_ph = layout.find_placeholder("dt")
    ftr_ph = layout.find_placeholder("ftr")
    sld_num_ph = layout.find_placeholder("sldNum")

    if title_ph is None and sub_ph is None:
        return build_cover_slide(
            title=title,
            subtitle=subtitle,
            date_label=date_label,
            watermark=watermark,
            theme=theme,
            kicker=kicker,
            logo=logo,
            master_footer_boxes=layout.master_footer_boxes,
        )

    s = _canvas_scale(theme)
    seq = _ShapeSeq()
    extra_rels: list[tuple[str, str]] = []
    shapes: list[str] = []
    if title_ph is not None:
        t_sz = _safe_placeholder_title_sz(title_ph, title, scale=s, is_cover=True)
        shapes.append(_placeholder_shape(seq, title_ph, [_inherited_para(title, sz=t_sz)], norm_autofit=True))
    if sub_ph is not None:
        sub_lines = [subtitle or kicker]
        if date_label and dt_ph is None:
            sub_lines.append(date_label)
        shapes.append(
            _placeholder_shape(
                seq, sub_ph, [_inherited_para(ln) for ln in sub_lines if ln], norm_autofit=True
            )
        )
    if dt_ph is not None and date_label and (dt_ph.y <= 0 or dt_ph.y >= int(theme.slide_h * 0.78)):
        shapes.append(_placeholder_shape(seq, dt_ph, [_inherited_para(date_label)], norm_autofit=True))
    footer_lbl = theme.footer_text or watermark
    if ftr_ph is not None and footer_lbl and (ftr_ph.y <= 0 or ftr_ph.y >= int(theme.slide_h * 0.78)):
        ftr_sz = _safe_placeholder_footer_sz(ftr_ph, footer_lbl, scale=s)
        shapes.append(
            _placeholder_shape(seq, ftr_ph, [_inherited_para(footer_lbl, sz=ftr_sz)], norm_autofit=True)
        )
    if logo is not None:
        avoid = tuple(
            list(layout.master_pic_boxes)
            + list(layout.master_footer_boxes)
            + [
                (p.x, p.y, p.cx, p.cy)
                for p in (title_ph, sub_ph, dt_ph, ftr_ph, sld_num_ph)
                if p and p.cx > 0 and p.cy > 0
            ]
        )
        logo_xml, _ = _place_logo(
            seq,
            logo,
            extra_rels,
            slide_w=theme.slide_w,
            slide_h=theme.slide_h,
            position=theme.logo_position,
            width_in=theme.logo_width_in * s,
            is_cover=True,
            avoid_boxes=avoid,
            warnings=warnings,
            slide_label="cover slide",
        )
        if logo_xml:
            shapes.append(logo_xml)
    return _slide_shell(shapes, bg_hex=None), extra_rels


def build_template_divider_slide(
    *,
    layout: LayoutSpec,
    section_num: int,
    heading: str,
    subtitle: str,
    watermark: str,
    theme: DeckTheme,
    logo: BrandLogoAsset | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build a section divider slide bound natively to the corporate template's Section Header layout."""
    title_ph = layout.find_placeholder("title", "ctrTitle")
    sub_ph = layout.find_placeholder("subTitle", "body", "obj")
    ftr_ph = layout.find_placeholder("ftr")
    dt_ph = layout.find_placeholder("dt")
    sld_num_ph = layout.find_placeholder("sldNum")
    if title_ph is None:
        return build_section_divider_slide(
            section_num=section_num,
            heading=heading,
            subtitle=subtitle,
            watermark=watermark,
            theme=theme,
            logo=logo,
            master_footer_boxes=layout.master_footer_boxes,
        )
    s = _canvas_scale(theme)
    seq = _ShapeSeq()
    extra_rels: list[tuple[str, str]] = []
    div_title = f"{section_num:02d}  {heading}"
    t_sz = _safe_placeholder_title_sz(title_ph, div_title, scale=s, is_cover=True)
    shapes: list[str] = [
        _placeholder_shape(seq, title_ph, [_inherited_para(div_title, sz=t_sz)], norm_autofit=True)
    ]
    if sub_ph is not None and subtitle:
        shapes.append(_placeholder_shape(seq, sub_ph, [_inherited_para(subtitle)], norm_autofit=True))
    footer_lbl = theme.footer_text or watermark
    if ftr_ph is not None and footer_lbl and (ftr_ph.y <= 0 or ftr_ph.y >= int(theme.slide_h * 0.78)):
        ftr_sz = _safe_placeholder_footer_sz(ftr_ph, footer_lbl, scale=s)
        shapes.append(
            _placeholder_shape(seq, ftr_ph, [_inherited_para(footer_lbl, sz=ftr_sz)], norm_autofit=True)
        )
    if logo is not None:
        avoid = tuple(
            list(layout.master_pic_boxes)
            + list(layout.master_footer_boxes)
            + [
                (p.x, p.y, p.cx, p.cy)
                for p in (title_ph, sub_ph, ftr_ph, dt_ph, sld_num_ph)
                if p and p.cx > 0 and p.cy > 0
            ]
        )
        logo_xml, _ = _place_logo(
            seq,
            logo,
            extra_rels,
            slide_w=theme.slide_w,
            slide_h=theme.slide_h,
            position=theme.logo_position,
            width_in=theme.logo_width_in * s,
            is_cover=True,
            avoid_boxes=avoid,
            warnings=warnings,
            slide_label=f"section {section_num}",
        )
        if logo_xml:
            shapes.append(logo_xml)
    return _slide_shell(shapes, bg_hex=None), extra_rels
