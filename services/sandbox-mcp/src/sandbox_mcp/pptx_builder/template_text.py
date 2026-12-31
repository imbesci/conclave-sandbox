from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.logos import _add_logo
from sandbox_mcp.pptx_builder.shapes import _inherited_para, _placeholder_shape
from sandbox_mcp.pptx_builder.slide_pen import SlidePen
from sandbox_mcp.pptx_builder.text_fit import _estimate_text_block_h_emu
from sandbox_mcp.pptx_templates.layouts import LayoutSpec, PlaceholderSpec


def _fill_placeholder(pen: SlidePen, placeholder: PlaceholderSpec, paragraphs: list[str]) -> None:
    pen.shapes.append(_placeholder_shape(pen.seq, placeholder, paragraphs, norm_autofit=True))


def _fill_title(pen: SlidePen, placeholder: PlaceholderSpec, text: str, *, is_cover: bool) -> None:
    size = _title_size(pen, placeholder, text, is_cover=is_cover)
    _fill_placeholder(pen, placeholder, [_inherited_para(text, sz=size)])


def _fill_footer(pen: SlidePen, placeholder: PlaceholderSpec, text: str) -> None:
    _fill_placeholder(pen, placeholder, [_inherited_para(text, sz=_footer_size(pen, placeholder, text))])


def _title_size(pen: SlidePen, placeholder: PlaceholderSpec, text: str, *, is_cover: bool) -> int | None:
    """Return a capped explicit `sz` ONLY if a native placeholder title would overflow at typical
    PowerPoint heading sizes; otherwise return `None` to inherit the layout's native font size untouched."""
    if placeholder.cx <= 0 or placeholder.cy <= 0 or not text:
        return None
    usual = 4000 if is_cover else 2800
    w = max(200_000, placeholder.cx - pen.emu(180_000))
    needed = _estimate_text_block_h_emu([text], w, sz_hundredths=pen.pt(usual), line_mult=1.18, bold=True)
    if needed <= int(placeholder.cy * 0.94):
        return None
    h = max(200_000, placeholder.cy - pen.emu(80_000))
    return pen.fit([text], w, h, base=usual, least=1400, line=1.15, bold=True)


def _footer_size(pen: SlidePen, placeholder: PlaceholderSpec, text: str) -> int | None:
    """Ensure narrow template footer placeholders never wrap past their single-line height."""
    if placeholder.cx <= 0 or placeholder.cy <= 0 or not text:
        return None
    w = max(200_000, placeholder.cx - pen.emu(180_000))
    h = max(140_000, placeholder.cy - pen.emu(60_000))
    if _estimate_text_block_h_emu([text], w, sz_hundredths=pen.pt(1000), line_mult=1.18) <= h:
        return None
    return pen.fit([text], w, h, base=1000, least=750, line=1.14)


def _is_at_the_bottom(pen: SlidePen, placeholder: PlaceholderSpec | None) -> bool:
    """Some templates have the footer or the date elsewhere, where it would be in the way."""
    return placeholder is not None and (placeholder.y <= 0 or placeholder.y >= int(pen.theme.slide_h * 0.78))


def _add_logo_beside_placeholders(
    pen: SlidePen,
    logo: Any,
    layout: LayoutSpec,
    placeholders: tuple[PlaceholderSpec | None, ...],
    *,
    is_cover: bool,
    slide_label: str,
    others: tuple[tuple[int, int, int, int], ...] = (),
) -> None:
    taken = tuple((p.x, p.y, p.cx, p.cy) for p in placeholders if p and p.cx > 0 and p.cy > 0)
    avoid = (*layout.master_pic_boxes, *layout.master_footer_boxes, *taken, *others)
    _add_logo(pen, logo, is_cover=is_cover, avoid=avoid, slide_label=slide_label)
