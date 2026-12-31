from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.assets import SlideImageAsset
from sandbox_mcp.pptx_builder.card_text import _text_lines
from sandbox_mcp.pptx_builder.pictures import _pic_shape
from sandbox_mcp.pptx_builder.side_text import _side_paragraphs
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.tables import _table_shape
from sandbox_mcp.pptx_templates.images import fit_image_box


def _add_image_body(pen: SlidePen, image: SlideImageAsset, sec: dict[str, Any], area: Box) -> None:
    """Add the image, and beside or under it the table or the text of the slide."""
    has_side = bool(sec["bullets"] or sec["text"] or sec["table"])
    caption_h = pen.emu(250_000) if image.caption else 0
    image_box, side_box = _divide_area(pen, image, has_side, caption_h, area)
    _add_framed_image(pen, image, image_box)
    if image.caption:
        gap = pen.emu(30_000)
        caption_box = Box(image_box.x, image_box.bottom + gap, image_box.w, caption_h - gap)
        pen.text("ImageCaption", caption_box, [pen.note(image.caption, pen.pt(900), align="ctr")])
    if side_box is None or side_box.w <= 0:
        return
    if sec["table"]:
        pen.shapes.append(_table_shape(pen, "ImgSideTable", side_box, sec["table"]))
    else:
        _add_text_beside_image(pen, sec["text"], sec["bullets"], side_box)


def _divide_area(
    pen: SlidePen, image: SlideImageAsset, has_side: bool, caption_h: int, area: Box
) -> tuple[Box, Box | None]:
    position = (image.position or "right").strip().lower()
    if has_side and position in ("right", "left"):
        image_w = int(area.w * 0.48)
        gap = pen.emu(220_000)
        side_w = area.w - image_w - gap
        is_right = position == "right"
        image_x = area.x + side_w + gap if is_right else area.x
        side_x = area.x if is_right else area.x + image_w + gap
        return (
            Box(image_x, area.y, image_w, area.h - caption_h),
            Box(side_x, area.y, side_w, area.h),
        )
    if has_side and position == "top":
        image_h = int(area.h * 0.56) - caption_h
        side_y = area.y + image_h + caption_h + pen.emu(140_000)
        return (
            area._replace(h=image_h),
            Box(area.x, side_y, area.w, max(pen.emu(500_000), area.bottom - side_y)),
        )
    return area._replace(h=area.h - caption_h), None


def _add_framed_image(pen: SlidePen, image: SlideImageAsset, box: Box) -> None:
    rel_id = pen.add_media(f"slide_img.{'jpg' if image.ext == 'jpeg' else 'png'}", image.data)
    pen.card("ImageFrame", box, radius=2500)
    pad = pen.emu(45_000)
    x, y, w, h, crop = fit_image_box(
        image.width_px,
        image.height_px,
        box.x + pad,
        box.y + pad,
        max(100_000, box.w - 2 * pad),
        max(100_000, box.h - 2 * pad),
        fit=image.fit,
    )
    pen.shapes.append(_pic_shape(pen.seq, "SlideImage", rel_id, x, y, w, h, src_rect=crop))


def _add_text_beside_image(pen: SlidePen, text: str, bullets: list[str], box: Box) -> None:
    size = pen.fit(
        _text_lines(text, bullets),
        box.w - pen.emu(330_000),
        box.h - pen.emu(260_000),
        base=1200,
        least=950,
        gap=6.5,
    )
    pen.card("ImgSideCard", box, radius=4000)
    pen.text(
        "ImgSideBody",
        box,
        _side_paragraphs(pen, text, bullets, size, after=(750, 650)),
        insets=(pen.emu(175_000), pen.emu(155_000), pen.emu(165_000), pen.emu(135_000)),
    )
