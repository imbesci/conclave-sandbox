from __future__ import annotations

from typing import Any

from sandbox_mcp.office.pptx.deck_edit import DeckEdit
from sandbox_mcp.office.pptx.pictures import _add_slide_picture, _replace_slide_picture
from sandbox_mcp.office.pptx.slide_parts import _safe_emu
from sandbox_mcp.office.pptx.text_edits import _extract_op_image_bytes
from sandbox_mcp.office.xlsx.cell_operations import _OpSpec

_SMALLEST_IMAGE_EMU = 91_440


def replace_image(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    slide_index, part = deck.slide_at(op["slide_index"])
    image = _extract_op_image_bytes(op, "replace_image", required=True)
    assert image is not None
    media_part = _replace_slide_picture(
        deck.parts,
        part,
        image,
        source_id=str(op["source_id"]) if op.get("source_id") is not None else None,
        shape_name=str(op["shape_name"]) if op.get("shape_name") is not None else None,
        image_index=int(op["image_index"]) if op.get("image_index") is not None else None,
    )
    deck.touched_slides.add(part)
    return {"slide_index": slide_index, "media_part": media_part}


def add_image(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    slide_index, part = deck.slide_at(op["slide_index"])
    image = _extract_op_image_bytes(op, "add_image", required=True)
    assert image is not None
    slide_w, slide_h = deck.catalog.slide_w, deck.catalog.slide_h
    x_emu = _safe_emu(
        op.get("x_in"), 0.7, min_emu=0, max_emu=max(0, slide_w - _SMALLEST_IMAGE_EMU), name="x_in"
    )
    y_emu = _safe_emu(
        op.get("y_in"), 1.5, min_emu=0, max_emu=max(0, slide_h - _SMALLEST_IMAGE_EMU), name="y_in"
    )
    media_part = _add_slide_picture(
        deck.parts,
        part,
        image,
        x_emu=x_emu,
        y_emu=y_emu,
        w_emu=_size_emu(op, "width_in", 4.5, slide_w - x_emu),
        h_emu=_size_emu(op, "height_in", 3.5, slide_h - y_emu),
        fit=str(op.get("fit") or "contain"),
        name=str(op.get("name") or "Image"),
    )
    deck.touched_slides.add(part)
    return {"slide_index": slide_index, "media_part": media_part}


def _size_emu(op: _OpSpec, name: str, default_in: float, room: int) -> int:
    return _safe_emu(
        op.get(name),
        default_in,
        min_emu=_SMALLEST_IMAGE_EMU,
        max_emu=max(_SMALLEST_IMAGE_EMU, room),
        name=name,
    )
