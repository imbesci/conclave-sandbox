from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _MAX_SHAPES_PER_SLIDE
from sandbox_mcp.pptx_qa.slide_record import AuditedText, SlideRecord
from sandbox_mcp.pptx_templates.shape_reading import _extract_solid_fill_hex, _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def _note_master_shapes(record: SlideRecord) -> None:
    """Note what the master and the layout put behind the slide."""
    slide = record.slide
    if slide.shows_master:
        _note_shapes_of(record, "master", slide.master_root)
    if slide.shows_layout:
        _note_shapes_of(record, "layout", slide.layout_root)


def _note_shapes_of(record: SlideRecord, source: str, root: LET._Element | None) -> None:
    tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree") if root is not None else None
    if tree is None:
        return
    for shape in tree.findall(f"{{{_NS_P}}}sp")[:_MAX_SHAPES_PER_SLIDE]:
        rect = _extract_xfrm_bounds(shape)
        if shape.find(f".//{{{_NS_P}}}ph") is not None or rect[2] <= 0 or rect[3] <= 0:
            continue
        props = shape.find(f"{{{_NS_P}}}spPr")
        fill = _extract_solid_fill_hex(props, record.slide.clr_scheme, record.slide.clr_map)
        if fill:
            record.filled_areas.append((rect, fill))
        text = "".join(t.text or "" for t in shape.findall(f".//{{{_NS_A}}}t")).strip()
        if text:
            name = _shape_name(shape, f"{source}_shape")
            record.texts.append(AuditedText(f"{source}:{name}", rect, rect, text, is_master=True))


def _shape_name(node: LET._Element, default: str) -> str:
    names = node.find(f".//{{{_NS_P}}}cNvPr")
    return ((names.get("name") if names is not None else "") or default).strip()
