from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_render.painter import SlidePainter
from sandbox_mcp.pptx_render.paragraphs import TextDefaults, WrappedParagraph, _Run, _wrap_paragraphs
from sandbox_mcp.pptx_templates.xml_names import _NS_A

_SHRINK_STEPS = (0.88, 0.78, 0.68, 0.58, 0.48)


def _draw_text_box(
    painter: SlidePainter,
    text_body: LET._Element,
    box: tuple[float, float, float, float],
    defaults: TextDefaults,
) -> None:
    x, y, w, h = box
    props = text_body.find(f"{{{_NS_A}}}bodyPr")
    left = _inset(props, "lIns", 91_440) * painter.size.x_scale
    right = _inset(props, "rIns", 91_440) * painter.size.x_scale
    top = _inset(props, "tIns", 45_720) * painter.size.y_scale
    bottom = _inset(props, "bIns", 45_720) * painter.size.y_scale
    inner_w = max(8.0, w - left - right)
    inner_h = max(8.0, h - top - bottom)
    paragraphs = _fit_paragraphs(painter, text_body, props, defaults, inner_w, inner_h)
    if not paragraphs:
        return
    spare = inner_h - sum(p.height for p in paragraphs)
    anchor = (props.get("anchor") or "t") if props is not None else "t"
    cursor = y + top
    if anchor == "ctr":
        cursor += max(0.0, spare / 2.0)
    elif anchor == "b":
        cursor += max(0.0, spare)
    for paragraph in paragraphs:
        cursor = _draw_paragraph(painter.draw, paragraph, x + left, cursor, inner_w)


def _inset(props: LET._Element | None, name: str, default: int) -> int:
    return _safe_int(props.get(name) if props is not None else None, default)


def _fit_paragraphs(
    painter: SlidePainter,
    text_body: LET._Element,
    props: LET._Element | None,
    defaults: TextDefaults,
    width: float,
    height: float,
) -> list[WrappedParagraph]:
    """Wrap the text; where the box shrinks its text to fit, also shrink the text until it does."""
    autofit = props.find(f"{{{_NS_A}}}normAutofit") if props is not None else None
    scale = 1.0
    if autofit is not None:
        saved_scale = _safe_int(autofit.get("fontScale"), 100_000)
        if saved_scale > 0:
            scale = max(0.4, min(1.0, saved_scale / 100_000.0))
    paragraphs = _wrap_paragraphs(painter, text_body, defaults, width, scale)
    if autofit is None or not paragraphs or sum(p.height for p in paragraphs) <= height * 1.03:
        return paragraphs
    for step in _SHRINK_STEPS:
        paragraphs = _wrap_paragraphs(painter, text_body, defaults, width, scale * step)
        if sum(p.height for p in paragraphs) <= height * 1.02:
            break
    return paragraphs


def _draw_paragraph(draw: Any, paragraph: WrappedParagraph, x: float, y: float, width: float) -> float:
    """Draw the lines, and return where the next paragraph starts."""
    y += paragraph.space_before
    for line in paragraph.lines:
        cursor = x
        if paragraph.align == "ctr":
            cursor += max(0.0, (width - _line_width(draw, line)) / 2.0)
        elif paragraph.align == "r":
            cursor += max(0.0, width - _line_width(draw, line))
        for text, font, color in line:
            draw.text((cursor, y), text, font=font, fill=color)
            cursor += _text_width(draw, text, font)
        y += paragraph.line_height
    return y + paragraph.space_after


def _line_width(draw: Any, line: list[_Run]) -> float:
    width = 0.0
    for text, font, _ in line:
        width += _text_width(draw, text, font)
    return width


def _text_width(draw: Any, text: str, font: Any) -> float:
    try:
        return float(draw.textlength(text, font=font))
    except Exception:
        return len(text) * 7.0
