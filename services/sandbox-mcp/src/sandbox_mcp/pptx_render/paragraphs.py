"""Reads the paragraphs of a text box and wraps them to its width."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_render.colors import _hex_to_rgba
from sandbox_mcp.pptx_render.drawing import _wrap_runs
from sandbox_mcp.pptx_render.fonts import _get_font
from sandbox_mcp.pptx_render.limits import _local
from sandbox_mcp.pptx_render.painter import SlidePainter, _is_serif, _Rgba
from sandbox_mcp.pptx_templates.xml_names import _NS_A

_MAX_PARAGRAPHS = 120
_Run = tuple[str, Any, _Rgba]


@dataclass(frozen=True)
class TextDefaults:
    size: int
    bold: bool
    align: str
    color: str
    serif: bool


@dataclass(frozen=True)
class WrappedParagraph:
    lines: list[list[_Run]]
    align: str
    line_height: float
    space_before: float
    space_after: float

    @property
    def height(self) -> float:
        return self.space_before + len(self.lines) * self.line_height + self.space_after


@dataclass
class _ParagraphStyle:
    align: str
    margin: float
    space_before: float = 0.0
    space_after: float = 0.0
    line_spacing: float = 1.18
    bullet: str = ""


def _wrap_paragraphs(
    painter: SlidePainter, text_body: LET._Element, defaults: TextDefaults, width: float, scale: float
) -> list[WrappedParagraph]:
    found = []
    for paragraph in text_body.findall(f"{{{_NS_A}}}p")[:_MAX_PARAGRAPHS]:
        style = _paragraph_style(painter, paragraph.find(f"{{{_NS_A}}}pPr"), defaults)
        runs, font_px = _paragraph_runs(painter, paragraph, style, defaults, scale)
        if not runs:
            continue
        room = max(12.0, width - (style.margin if not style.bullet else 0.0))
        lines = _wrap_runs(painter.draw, runs, room)
        if lines:
            found.append(
                WrappedParagraph(
                    lines=lines,
                    align=style.align,
                    line_height=font_px * style.line_spacing,
                    space_before=style.space_before,
                    space_after=style.space_after,
                )
            )
    return found


def _paragraph_style(
    painter: SlidePainter, props: LET._Element | None, defaults: TextDefaults
) -> _ParagraphStyle:
    if props is None:
        return _ParagraphStyle(align=defaults.align, margin=0 * painter.size.x_scale)
    style = _ParagraphStyle(
        align=props.get("algn") or defaults.align,
        margin=max(0, _safe_int(props.get("marL"), 0)) * painter.size.x_scale,
    )
    before = props.find(f"{{{_NS_A}}}spcBef/{{{_NS_A}}}spcPts")
    if before is not None:
        style.space_before = max(0, _safe_int(before.get("val"), 0)) / 100.0 * painter.size.point
    after = props.find(f"{{{_NS_A}}}spcAft/{{{_NS_A}}}spcPts")
    if after is not None:
        style.space_after = max(0, _safe_int(after.get("val"), 0)) / 100.0 * painter.size.point
    spacing = props.find(f"{{{_NS_A}}}lnSpc/{{{_NS_A}}}spcPct")
    if spacing is not None:
        percent = _safe_int(spacing.get("val"), 118_000)
        if percent > 0:
            style.line_spacing = max(1.0, min(1.5, percent / 100_000.0))
    bullet = props.find(f"{{{_NS_A}}}buChar")
    if bullet is not None and bullet.get("char"):
        style.bullet = f"{bullet.get('char')} "
    return style


def _paragraph_runs(
    painter: SlidePainter,
    paragraph: LET._Element,
    style: _ParagraphStyle,
    defaults: TextDefaults,
    scale: float,
) -> tuple[list[_Run], float]:
    """The pieces of text with their font and color, and the size of the biggest font."""
    runs: list[_Run] = []
    biggest = max(7.0, (defaults.size / 100.0) * painter.size.point * scale)
    bullet = style.bullet
    for child in paragraph:
        kind = _local(child.tag)
        text_element = child.find(f"{{{_NS_A}}}t") if kind in ("r", "fld") else None
        if text_element is None:
            continue
        text = text_element.text or ""
        if kind == "fld" and child.get("type") == "slidenum" and not text:
            text = painter.slide_number
        if bullet and text:
            text, bullet = bullet + text, ""
        font, font_px, color = _run_style(painter, child.find(f"{{{_NS_A}}}rPr"), defaults, scale)
        biggest = max(biggest, font_px)
        runs.append((text, font, color))
    return runs, biggest


def _run_style(
    painter: SlidePainter, props: LET._Element | None, defaults: TextDefaults, scale: float
) -> tuple[Any, float, _Rgba]:
    from PIL import ImageFont

    size, bold, serif, color = defaults.size, defaults.bold, defaults.serif, None
    if props is not None:
        size = _safe_int(props.get("sz"), 0) or defaults.size
        if props.get("b") is not None:
            bold = props.get("b") == "1"
        latin = props.find(f"{{{_NS_A}}}latin")
        if latin is not None and latin.get("typeface"):
            serif = _is_serif(latin.get("typeface", ""))
        color = painter.look.fill_of(props)
    size = max(400, min(40_000, size))
    font_px = max(7.0, min(320.0, (size / 100.0) * painter.size.point * scale))
    font = _get_font(ImageFont, size_px=round(font_px), bold=bold, serif=serif, cache=painter.fonts)
    return font, font_px, color or _hex_to_rgba(defaults.color)
