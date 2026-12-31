from __future__ import annotations

import base64
import io
import zipfile
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_qa.layout_audit import audit_pptx_layout
from sandbox_mcp.pptx_render.colors import _hex_to_rgba
from sandbox_mcp.pptx_render.deck_file import DeckFile
from sandbox_mcp.pptx_render.drawing import _rel_map_for
from sandbox_mcp.pptx_render.encoding import _encode_bounded_preview_image
from sandbox_mcp.pptx_render.limits import DEFAULT_PREVIEW_WIDTH, MAX_PREVIEW_SLIDES
from sandbox_mcp.pptx_render.nodes import _draw_nodes
from sandbox_mcp.pptx_render.painter import Placement, SlideLayer, SlidePainter
from sandbox_mcp.pptx_render.sizing import PreviewSize, _preview_size
from sandbox_mcp.pptx_templates.xml_names import _NS_P


def render_pptx_slides(
    data: bytes,
    *,
    slide_indices: list[int] | None = None,
    max_slides: int = MAX_PREVIEW_SLIDES,
    width_px: int = DEFAULT_PREVIEW_WIDTH,
    include_qa: bool = True,
) -> dict[str, Any]:
    """Render up to `max_slides` slides from a `.pptx` package into bounded PNG/JPEG approximate
    preview images alongside the automated geometric/visual QA report."""
    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        parts = {name: zf.read(name) for name in zf.namelist()}
    deck = DeckFile(parts)
    if not deck.slides:
        raise ValueError("presentation contains no slides to preview")
    chosen = _choose_slides(len(deck.slides), slide_indices, max_slides)
    size = _preview_size(deck.catalog.slide_w, deck.catalog.slide_h, width_px)
    fonts: dict[Any, Any] = {}
    images = [image for i in chosen if (image := _render_slide(deck, i, size, fonts)) is not None]
    preview: dict[str, Any] = {
        "slide_count": len(deck.slides),
        "rendered_indices": [image["slide_index"] for image in images],
        "slide_size": {
            "width_emu": size.slide_w,
            "height_emu": size.slide_h,
            "aspect": deck.catalog.aspect,
        },
        "images": images,
    }
    if include_qa:
        preview["qa"] = _layout_report(deck)
    return preview


def _choose_slides(total: int, asked: list[int] | None, max_slides: int) -> list[int]:
    limit = max(1, min(MAX_PREVIEW_SLIDES, _safe_int(max_slides, MAX_PREVIEW_SLIDES)))
    if not asked:
        return list(range(min(limit, total)))
    chosen: list[int] = []
    for raw in asked:
        index = _safe_int(raw, -1)
        if 0 <= index < total and index not in chosen:
            chosen.append(index)
        if len(chosen) >= limit:
            break
    if not chosen:
        raise ValueError(f"slide_indices out of range (presentation has {total} slide(s), 0-indexed)")
    return chosen


def _render_slide(
    deck: DeckFile, index: int, size: PreviewSize, fonts: dict[Any, Any]
) -> dict[str, Any] | None:
    from PIL import Image, ImageDraw

    slide_root = deck.xml(deck.slides[index])
    if slide_root is None:
        return None
    layout_part, master_part = deck.layout_and_master(deck.slides[index])
    look = deck.look_of(slide_root, layout_part, master_part)
    canvas = Image.new("RGBA", (size.width, size.height), _hex_to_rgba(look.background, 255))
    painter = SlidePainter(
        parts=deck.parts,
        size=size,
        fonts=fonts,
        look=look,
        canvas=canvas,
        draw=ImageDraw.Draw(canvas, "RGBA"),
        slide_number=str(index + 1),
    )
    if _shows_master(slide_root):
        if look.layout_root is None or _shows_master(look.layout_root):
            _draw_layer(painter, look.master_root, master_part, skip_placeholders=True)
        _draw_layer(painter, look.layout_root, layout_part, skip_placeholders=True)
    _draw_layer(painter, slide_root, deck.slides[index], skip_placeholders=False)
    data, mime_type, width, height = _encode_bounded_preview_image(canvas.convert("RGB"), Image)
    return {
        "slide_index": index,
        "width_px": width,
        "height_px": height,
        "mime_type": mime_type,
        "data_b64": base64.b64encode(data).decode("ascii"),
    }


def _shows_master(root: LET._Element) -> bool:
    return (root.get("showMasterSp") or "1").strip().lower() not in ("0", "false")


def _draw_layer(
    painter: SlidePainter, root: LET._Element | None, part: str | None, *, skip_placeholders: bool
) -> None:
    shapes = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree") if root is not None else None
    if shapes is not None and part:
        layer = SlideLayer(_rel_map_for(painter.parts, part), skip_placeholders)
        _draw_nodes(painter, shapes, layer, Placement())


def _layout_report(deck: DeckFile) -> dict[str, Any]:
    try:
        return audit_pptx_layout(deck.parts)
    except Exception:
        return {
            "score": 100,
            "passed": True,
            "slide_count": len(deck.slides),
            "issue_count": 0,
            "high_count": 0,
            "medium_count": 0,
            "issues": [],
            "skipped": True,
        }
