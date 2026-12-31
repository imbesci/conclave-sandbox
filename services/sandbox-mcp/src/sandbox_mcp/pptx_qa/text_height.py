"""Estimates how high the text of a shape is, and which font sizes and color it has."""

from __future__ import annotations

from dataclasses import dataclass

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_qa.slide_record import SlideRecord
from sandbox_mcp.pptx_qa.text_size import _estimate_paragraph_height_pt, _extract_placeholder_default_style
from sandbox_mcp.pptx_templates.shape_reading import _extract_solid_fill_hex
from sandbox_mcp.pptx_templates.xml_names import _NS_A

_NO_SIZE = 999_999


@dataclass
class TextMeasure:
    height: float = 0.0
    smallest: int = _NO_SIZE
    biggest: int = 0
    color: str | None = None


def _measure_text(
    record: SlideRecord,
    paragraphs: list[LET._Element],
    width: int,
    placeholder: tuple[str, str | None] | None,
) -> TextMeasure:
    """The height is in points."""
    size, bold, inherited_color = int(1400 * record.scale), False, None
    if placeholder:
        size, bold, _, inherited_color = _extract_placeholder_default_style(
            record.slide.layout_root,
            record.slide.master_root,
            *placeholder,
            scale=record.scale,
            clr_scheme=record.slide.clr_scheme,
            clr_map=record.slide.clr_map,
        )
    measure = TextMeasure()
    for paragraph in paragraphs:
        if not _paragraph_text(paragraph):
            continue
        measure.color = measure.color or _first_color(record, paragraph)
        margin, space_after, line_spacing = _paragraph_spacing(paragraph)
        height, smallest, biggest = _estimate_paragraph_height_pt(
            paragraph, max(100_000, width - margin), def_sz=size, def_bold=bold, ln_mult=line_spacing
        )
        measure.smallest = min(measure.smallest, smallest)
        measure.biggest = max(measure.biggest, biggest)
        measure.height += height + space_after
    measure.color = measure.color or inherited_color
    return measure


def _paragraph_text(paragraph: LET._Element) -> str:
    return "".join(t.text or "" for t in paragraph.findall(f".//{{{_NS_A}}}t")).strip()


def _first_color(record: SlideRecord, paragraph: LET._Element) -> str | None:
    for props in paragraph.findall(f".//{{{_NS_A}}}rPr"):
        color = _extract_solid_fill_hex(props, record.slide.clr_scheme, record.slide.clr_map)
        if color:
            return color
    return None


def _paragraph_spacing(paragraph: LET._Element) -> tuple[int, float, float]:
    """The left margin in EMU, the space after in points, and the line spacing."""
    props = paragraph.find(f"{{{_NS_A}}}pPr")
    if props is None:
        return 0, 0.0, 1.20
    margin = max(0, _safe_int(props.get("marL"), 0))
    space_after, line_spacing = 0.0, 1.20
    after = props.find(f"{{{_NS_A}}}spcAft/{{{_NS_A}}}spcPts")
    if after is not None:
        space_after = max(0, _safe_int(after.get("val"), 0)) / 100.0
    spacing = props.find(f"{{{_NS_A}}}lnSpc/{{{_NS_A}}}spcPct")
    if spacing is not None:
        percent = _safe_int(spacing.get("val"), 120_000)
        if percent > 0:
            line_spacing = max(1.05, min(1.5, percent / 100_000.0))
    return margin, space_after, line_spacing
