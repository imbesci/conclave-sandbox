from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset, SlideAssets, SlideImageAsset
from sandbox_mcp.pptx_builder.layout_theme import _effective_layout_theme
from sandbox_mcp.pptx_builder.sections import _normalize_section
from sandbox_mcp.pptx_builder.shapes import _inherited_para, _placeholder_shape
from sandbox_mcp.pptx_builder.slide_body import _add_slide_body
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.template_footer import _add_own_footer
from sandbox_mcp.pptx_builder.template_header import _add_own_header
from sandbox_mcp.pptx_builder.template_text import (
    _add_logo_beside_placeholders,
    _fill_footer,
    _fill_placeholder,
    _fill_title,
    _is_at_the_bottom,
)
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.layouts import LayoutSpec, PlaceholderSpec

_RICH_PARTS = ("metrics", "chart", "table", "icon_items", "steps", "callout")


def build_template_content_slide(
    *,
    layout: LayoutSpec,
    section: dict[str, Any],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    assets: SlideAssets | None = None,
    logo: BrandLogoAsset | None = None,
    slide_image: SlideImageAsset | None = None,
    styling_mode: str = "theme_master",
) -> tuple[str, list[tuple[str, str]]]:
    """Build a content slide inheriting the corporate Slide Layout's master chrome, placeholders, and safe content box."""
    sec = _normalize_section(section)
    own_look = styling_mode == "slide_shapes"
    pen = SlidePen(theme if own_look else _effective_layout_theme(layout, theme), assets)
    title_place = layout.find_placeholder("title", "ctrTitle")
    footer_place, number_place = (
        place if _is_at_the_bottom(pen, place) else None
        for place in (layout.find_placeholder("ftr"), layout.find_placeholder("sldNum"))
    )

    own_header: tuple[Box, int] | None = None
    if title_place is not None:
        title = f"{sec['kicker'].upper()} — {sec['heading']}" if sec["kicker"] else sec["heading"]
        _fill_title(pen, title_place, title, is_cover=False)
    else:
        own_header = _add_own_header(pen, sec)
    content_box = layout.content_box
    others = [own_header[0]] if own_header else []
    if content_box[2] > 0 and content_box[3] > 0:
        others.append(content_box)
    _add_logo_beside_placeholders(
        pen,
        logo,
        layout,
        (title_place, footer_place, number_place),
        is_cover=False,
        slide_label=f"slide {slide_num}",
        others=tuple(others),
    )

    body_bottom = content_box[1] + content_box[3]
    if not _fill_body_placeholders(pen, layout, sec, has_image=slide_image is not None):
        if own_header:
            box = _box_under_own_header(pen, layout, own_header[1])
        else:
            box = _box_under_title(pen, title_place, sec["subtitle"], Box(*content_box))
        body_bottom = box.bottom
        _add_slide_body(pen, sec, box, slide_image)

    footer = theme.footer_text or (f"{deck_title}  ·  {watermark}" if watermark else deck_title)
    if footer_place is not None and footer:
        _fill_footer(pen, footer_place, footer[:130])
    elif footer and (theme.footer_text or title_place is None or not layout.placeholders):
        page = f"{slide_num} / {total_slides}" if total_slides > 0 and number_place is None else ""
        _add_own_footer(pen, layout, footer, page, body_bottom)
    if number_place is not None and total_slides > 0:
        pen.shapes.append(_placeholder_shape(pen.seq, number_place, [_slide_number_xml(slide_num)]))

    background = sec["override_bg"]
    if background is None and own_look and pen.theme.bg.upper() != (layout.bg_hex or "FFFFFF").upper():
        background = pen.theme.bg
    return pen.slide(background)


def _slide_number_xml(number: int) -> str:
    return (
        '<a:p><a:fld id="{B6F15528-F159-4107-2D04-8519D502C07D}" type="slidenum">'
        f'<a:rPr lang="en-US" smtClean="0"/><a:t>{number}</a:t></a:fld></a:p>'
    )


def _fill_body_placeholders(
    pen: SlidePen, layout: LayoutSpec, sec: dict[str, Any], *, has_image: bool
) -> bool:
    """Plain text and two plain columns go in the layout's own places. Returns whether they did."""
    if has_image or sec["subtitle"] or any(sec[name] for name in _RICH_PARTS):
        return False
    places = layout.column_placeholder_pairs()
    columns = sec["columns"]
    if not columns and (sec["bullets"] or sec["text"]) and places:
        texts = [sec["text"], *sec["bullets"]] if sec["text"] else sec["bullets"]
        _fill_placeholder(pen, places[0][1], [_inherited_para(text, bold_lead=True) for text in texts])
        return True
    if len(columns) == 2 and len(places) >= 2 and not any(column.get("icon") for column in columns):
        for column, (heading_place, body_place) in zip(columns, places):
            _fill_column(pen, column, heading_place, body_place)
        return True
    return False


def _fill_column(
    pen: SlidePen, column: dict[str, Any], heading_place: PlaceholderSpec | None, body_place: PlaceholderSpec
) -> None:
    heading = str(column.get("heading") or column.get("title") or "").strip()
    text = str(column.get("text") or column.get("body") or "").strip()
    paragraphs = []
    if heading and heading_place is not None:
        _fill_placeholder(pen, heading_place, [_inherited_para(heading)])
    elif heading:
        paragraphs.append(_inherited_para(f"**{heading}**", bold_lead=True))
    if text:
        paragraphs.append(_inherited_para(text, bold_lead=True))
    level = 1 if heading and heading_place is None else 0
    for bullet in column.get("bullets") or column.get("items") or []:
        if str(bullet).strip():
            paragraphs.append(_inherited_para(str(bullet).strip(), bold_lead=True, level=level))
    _fill_placeholder(pen, body_place, paragraphs)


def _box_under_own_header(pen: SlidePen, layout: LayoutSpec, top: int) -> Box:
    bottom = int(pen.theme.slide_h * 0.90)
    if layout.master_footer_boxes:
        bottom = min(bottom, *(box[1] - pen.emu(130_000) for box in layout.master_footer_boxes))
    w = pen.theme.slide_w - 2 * pen.margin
    return Box(pen.margin, top, w, max(pen.emu(1_000_000), bottom - top))


def _box_under_title(pen: SlidePen, title: PlaceholderSpec | None, subtitle: str, box: Box) -> Box:
    bottom = box.bottom
    if title is not None and title.cy > 0 and title.y + title.cy < int(pen.theme.slide_h * 0.45):
        top = title.y + title.cy + pen.emu(95_000)
        if box.y < top:
            box = box._replace(y=top, h=max(pen.emu(900_000), bottom - top))
    if subtitle:
        h = min(pen.emu(340_000), int(box.h * 0.10))
        size = pen.fit([subtitle], box.w, h, base=1150, least=900, line=1.18)
        pen.text("SlideSubtitle", box._replace(h=h), [pen.note(subtitle, size)])
        top = box.y + h + pen.emu(75_000)
        box = box._replace(y=top, h=max(pen.emu(800_000), bottom - top))
    return box
