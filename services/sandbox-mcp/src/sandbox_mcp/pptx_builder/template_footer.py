from __future__ import annotations

from sandbox_mcp.pptx_builder.footers import _free_footer_span, _overlaps_any
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_templates.layouts import LayoutSpec


def _add_own_footer(pen: SlidePen, layout: LayoutSpec, footer: str, page: str, body_bottom: int) -> None:
    """Add a footer, and the page number if there is one, to a slide whose layout has no place for them."""
    theme, x = pen.theme, pen.margin
    h, edge = pen.emu(240_000), pen.emu(40_000)
    y = max(body_bottom + pen.emu(65_000), theme.slide_h - pen.emu(420_000))
    for _, box_y, _, _ in layout.master_footer_boxes:
        if box_y >= body_bottom + edge and box_y + h <= theme.slide_h - edge:
            y = box_y
    if y + h > theme.slide_h - edge:
        return
    if any(box_x + box_w // 2 >= theme.slide_w // 2 for box_x, _, box_w, _ in layout.master_footer_boxes):
        page = ""
    right = theme.slide_w - x - (pen.emu(1_400_000) if page else 0)
    span = _free_footer_span(pen, x, right, y, h, layout.master_footer_boxes)
    if span is not None:
        text = pen.note(footer[:130], pen.pt(850), theme.footer, align=span.align)
        pen.text("BrandFooter", Box(span.x, y, span.w, h), [text], anchor="ctr")
    if not page:
        return
    page_w = pen.emu(1_300_000)
    page_box = Box(theme.slide_w - x - page_w, y, page_w, h)
    is_free = not _overlaps_any(*page_box, layout.master_footer_boxes, pen.emu(120_000))
    if is_free and (span is None or span.x + span.w <= page_box.x - pen.emu(100_000)):
        number = pen.heading(page, pen.pt(850), theme.muted, align="r")
        pen.text("FooterPage", page_box, [number], anchor="ctr")
