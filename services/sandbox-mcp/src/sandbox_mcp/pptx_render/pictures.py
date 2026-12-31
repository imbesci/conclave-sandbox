from __future__ import annotations

import io
import math
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_render.limits import _MAX_EMBEDDED_IMAGE_DIM, _MAX_EMBEDDED_IMAGE_PIXELS
from sandbox_mcp.pptx_render.painter import Placement, SlideLayer, SlidePainter
from sandbox_mcp.pptx_templates.shape_reading import _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_OREL, _NS_P


def _draw_picture(painter: SlidePainter, node: LET._Element, layer: SlideLayer, placement: Placement) -> None:
    if layer.skip_placeholders and node.find(f".//{{{_NS_P}}}ph") is not None:
        return
    x, y, cx, cy = _extract_xfrm_bounds(node)
    if cx <= 0 or cy <= 0:
        return
    blip = node.find(f".//{{{_NS_A}}}blip")
    if blip is None:
        return
    media_part = layer.rels.get(blip.get(f"{{{_NS_OREL}}}embed") or "")
    if not media_part or media_part not in painter.parts:
        return
    box = placement.box(painter.size, x, y, cx, cy)
    if box[2] < 1.0 or box[3] < 1.0:
        return
    visible = _visible_part(painter, box)
    if visible is not None:
        crop = node.find(f"{{{_NS_P}}}blipFill/{{{_NS_A}}}srcRect")
        _paste_picture(painter, painter.parts[media_part], crop, box, visible)


def _visible_part(
    painter: SlidePainter, box: tuple[float, float, float, float]
) -> tuple[int, int, int, int] | None:
    """The left, top, right and bottom of what falls on the canvas."""
    x, y, w, h = box
    left = max(0, math.floor(x))
    top = max(0, math.floor(y))
    right = min(painter.size.width, math.ceil(x + w))
    bottom = min(painter.size.height, math.ceil(y + h))
    if right <= left or bottom <= top:
        return None
    return left, top, right, bottom


def _paste_picture(
    painter: SlidePainter,
    data: bytes,
    crop: LET._Element | None,
    box: tuple[float, float, float, float],
    visible: tuple[int, int, int, int],
) -> None:
    from PIL import Image

    left, top, right, bottom = visible
    pixels_allowed = Image.MAX_IMAGE_PIXELS
    Image.MAX_IMAGE_PIXELS = _MAX_EMBEDDED_IMAGE_PIXELS
    try:
        with Image.open(io.BytesIO(data)) as opened:
            w, h = opened.size
            if not 0 < w <= _MAX_EMBEDDED_IMAGE_DIM or not 0 < h <= _MAX_EMBEDDED_IMAGE_DIM:
                return
            if w * h > _MAX_EMBEDDED_IMAGE_PIXELS:
                return
            picture = opened.convert("RGBA")
            if crop is not None:
                picture = _crop_as_asked(picture, crop)
            picture = _crop_to_visible(picture, box, visible)
            picture = picture.resize((right - left, bottom - top), Image.Resampling.LANCZOS)
            painter.canvas.alpha_composite(picture, (left, top))
    except Exception:
        pass
    finally:
        Image.MAX_IMAGE_PIXELS = pixels_allowed


def _crop_as_asked(picture: Any, crop: LET._Element) -> Any:
    w, h = picture.size
    left = max(0, min(w - 1, int(w * _safe_int(crop.get("l"), 0) / 100_000)))
    top = max(0, min(h - 1, int(h * _safe_int(crop.get("t"), 0) / 100_000)))
    right = max(left + 1, min(w, w - int(w * _safe_int(crop.get("r"), 0) / 100_000)))
    bottom = max(top + 1, min(h, h - int(h * _safe_int(crop.get("b"), 0) / 100_000)))
    return picture.crop((left, top, right, bottom))


def _crop_to_visible(
    picture: Any, box: tuple[float, float, float, float], visible: tuple[int, int, int, int]
) -> Any:
    x, y, box_w, box_h = box
    left, top, right, bottom = visible
    if left <= x and top <= y and right >= x + box_w and bottom >= y + box_h:
        return picture
    w, h = picture.size
    from_x = max(0.0, min(1.0, (left - x) / box_w))
    from_y = max(0.0, min(1.0, (top - y) / box_h))
    to_x = max(from_x, min(1.0, (right - x) / box_w))
    to_y = max(from_y, min(1.0, (bottom - y) / box_h))
    crop_left = max(0, min(w - 1, math.floor(from_x * w)))
    crop_top = max(0, min(h - 1, math.floor(from_y * h)))
    crop_right = max(crop_left + 1, min(w, math.ceil(to_x * w)))
    crop_bottom = max(crop_top + 1, min(h, math.ceil(to_y * h)))
    return picture.crop((crop_left, crop_top, crop_right, crop_bottom))
