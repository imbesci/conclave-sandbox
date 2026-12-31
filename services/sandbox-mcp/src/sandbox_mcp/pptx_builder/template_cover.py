from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset, SlideAssets
from sandbox_mcp.pptx_builder.cover_slide import build_cover_slide
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide
from sandbox_mcp.pptx_builder.shapes import _inherited_para
from sandbox_mcp.pptx_builder.slide_pen import SlidePen
from sandbox_mcp.pptx_builder.template_text import (
    _add_logo_beside_placeholders,
    _fill_footer,
    _fill_placeholder,
    _fill_title,
    _is_at_the_bottom,
)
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
    title_place = layout.find_placeholder("ctrTitle", "title")
    subtitle_place = layout.find_placeholder("subTitle", "body", "obj")
    date_place = layout.find_placeholder("dt")
    footer_place = layout.find_placeholder("ftr")
    if title_place is None and subtitle_place is None:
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
    pen = SlidePen(theme, SlideAssets(warnings=warnings))
    if title_place is not None:
        _fill_title(pen, title_place, title, is_cover=True)
    if subtitle_place is not None:
        lines = [subtitle or kicker, "" if date_place else date_label]
        _fill_placeholder(pen, subtitle_place, [_inherited_para(line) for line in lines if line])
    if date_place is not None and date_label and _is_at_the_bottom(pen, date_place):
        _fill_placeholder(pen, date_place, [_inherited_para(date_label)])
    footer = theme.footer_text or watermark
    if footer_place is not None and footer and _is_at_the_bottom(pen, footer_place):
        _fill_footer(pen, footer_place, footer)
    places = (title_place, subtitle_place, date_place, footer_place, layout.find_placeholder("sldNum"))
    _add_logo_beside_placeholders(pen, logo, layout, places, is_cover=True, slide_label="cover slide")
    return pen.slide(None)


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
    title_place = layout.find_placeholder("title", "ctrTitle")
    subtitle_place = layout.find_placeholder("subTitle", "body", "obj")
    footer_place = layout.find_placeholder("ftr")
    if title_place is None:
        return build_section_divider_slide(
            section_num=section_num,
            heading=heading,
            subtitle=subtitle,
            watermark=watermark,
            theme=theme,
            logo=logo,
            master_footer_boxes=layout.master_footer_boxes,
        )
    pen = SlidePen(theme, SlideAssets(warnings=warnings))
    _fill_title(pen, title_place, f"{section_num:02d}  {heading}", is_cover=True)
    if subtitle_place is not None and subtitle:
        _fill_placeholder(pen, subtitle_place, [_inherited_para(subtitle)])
    footer = theme.footer_text or watermark
    if footer_place is not None and footer and _is_at_the_bottom(pen, footer_place):
        _fill_footer(pen, footer_place, footer)
    others = (layout.find_placeholder("dt"), layout.find_placeholder("sldNum"))
    _add_logo_beside_placeholders(
        pen,
        logo,
        layout,
        (title_place, subtitle_place, footer_place, *others),
        is_cover=True,
        slide_label=f"section {section_num}",
    )
    return pen.slide(None)
