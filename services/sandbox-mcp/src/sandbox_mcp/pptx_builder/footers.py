from __future__ import annotations

from typing import NamedTuple

from sandbox_mcp.pptx_builder.slide_pen import SlidePen

_Boxes = tuple[tuple[int, int, int, int], ...]


class FooterSpan(NamedTuple):
    x: int
    w: int
    align: str


def _overlaps_any(x: int, y: int, w: int, h: int, boxes: _Boxes, pad: int) -> bool:
    return any(
        x < bx + bw + pad and x + w > bx - pad and y < by + bh + pad and y + h > by - pad
        for bx, by, bw, bh in boxes
    )


def _free_footer_span(
    pen: SlidePen, left: int, right: int, y: int, h: int, footer_boxes: _Boxes
) -> FooterSpan | None:
    """Place a synthesized footer band without overlapping left, center, or right
    master footer boxes (Low #5). Returns `None` if the bottom band is occupied on both sides."""
    slide_w = pen.theme.slide_w
    pad, least_w = pen.emu(180_000), pen.emu(1_800_000)
    for box_x, box_y, box_w, box_h in footer_boxes:
        if not (y < box_y + box_h + pad and y + h > box_y - pad):
            continue
        if box_x + box_w // 2 >= slide_w // 2:
            right = min(right, box_x - pad)
        else:
            left = max(left, box_x + box_w + pad)
    w = right - left
    if w >= least_w and not _overlaps_any(left, y, w, h, footer_boxes, pad // 2):
        return FooterSpan(left, w, "r" if left > slide_w * 0.45 else "l")
    left = slide_w // 2 + pad
    w = slide_w - pen.margin - left
    if w >= least_w and not _overlaps_any(left, y, w, h, footer_boxes, pad // 2):
        return FooterSpan(left, w, "r")
    return None
