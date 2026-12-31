from __future__ import annotations

import re
from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.pptx.deck_edit import DeckEdit
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.shape_text import (
    _autofit_edited_pptx_shape,
    _collect_slide_text_boxes,
    _shape_text_snapshot,
)
from sandbox_mcp.office.pptx.text_edits import _pptx_replace_txbody, _splice_pptx_paragraph_replace
from sandbox_mcp.office.xlsx.cell_operations import _OpSpec
from sandbox_mcp.office.xml_basics import _to_xml_bytes, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_A, _NS_P


def replace_text(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    find_s = str(op["find"])
    repl_s = strip_xml_ctrl(op["replace"])
    if not find_s:
        raise ValueError("replace_text requires non-empty find")
    source_id = str(op["source_id"]) if op.get("source_id") is not None else None
    hits = 0
    for part in _parts_to_search(deck, op.get("slide_index"), bool(op.get("include_masters", False))):
        root = deck.read(part)
        changed = _replace_in_part(deck, root, find_s, repl_s, source_id)
        hits += changed
        if changed:
            deck.parts[part] = _to_xml_bytes(root)
            if part.startswith("ppt/slides/"):
                deck.touched_slides.add(part)
            else:
                deck.audit_all_slides = True
    return {"paragraphs_updated": hits}


def _parts_to_search(deck: DeckEdit, slide_index: Any, include_masters: bool) -> list[str]:
    if slide_index is not None:
        return [deck.slide_at(slide_index)[1]]
    found = [part for _, _, part in deck.slides]
    if include_masters:
        masters = re.compile(r"ppt/(?:slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml")
        found.extend(sorted(part for part in deck.parts if masters.fullmatch(part)))
    return found


def _replace_in_part(
    deck: DeckEdit, root: LET._Element, find_s: str, repl_s: str, source_id: str | None
) -> int:
    """Replace the text in every shape and table, and shrink a shape whose text no longer fits."""
    paragraphs_changed = 0
    neighbors: list[tuple[LET._Element, int, int, int]] | None = None
    for shape in root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame"):
        if source_id is not None:
            names = shape.find(f".//{{{_NS_P}}}cNvPr")
            if names is None or names.get("id") != source_id:
                continue
        before = _shape_text_snapshot(shape) if shape.tag == f"{{{_NS_P}}}sp" else None
        changed = sum(
            _splice_pptx_paragraph_replace(paragraph, find_s, repl_s) > 0
            for paragraph in shape.findall(f".//{{{_NS_A}}}p")
        )
        paragraphs_changed += changed
        if changed and before is not None:
            if neighbors is None:
                neighbors = _collect_slide_text_boxes(root)
            _autofit_edited_pptx_shape(
                shape,
                orig_paras=before,
                slide_root=root,
                slide_w=deck.catalog.slide_w,
                slide_h=deck.catalog.slide_h,
                neighbor_boxes=neighbors,
            )
    return paragraphs_changed


def update_shape_text(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    slide_index, part = deck.slide_at(op["slide_index"])
    root = deck.read(part)
    source_id = str(op["source_id"]) if op.get("source_id") is not None else None
    shape_name = op.get("shape_name")
    shape = _find_shape(root, source_id, shape_name)
    if shape is None:
        raise ValueError("target shape not found on slide")
    _set_shape_text(deck, op, root, shape)
    deck.write_slide(part, root)
    return {"slide_index": slide_index, "source_id": source_id, "shape_name": shape_name}


def _find_shape(root: LET._Element, source_id: str | None, shape_name: Any) -> LET._Element | None:
    for shape in root.findall(f".//{{{_NS_P}}}sp"):
        names = shape.find(f".//{{{_NS_P}}}cNvPr")
        if names is None:
            continue
        if source_id is not None and names.get("id") == source_id:
            return shape
        if shape_name is not None and names.get("name") == str(shape_name):
            return shape
    return None


def _set_shape_text(deck: DeckEdit, op: _OpSpec, root: LET._Element, shape: LET._Element) -> None:
    before = _shape_text_snapshot(shape)
    text_body = shape.find(f"{{{_NS_P}}}txBody")
    if text_body is None:
        text_body = LET.Element(f"{{{_NS_P}}}txBody")
        extensions = shape.find(f"{{{_NS_P}}}extLst")
        if extensions is not None:
            shape.insert(shape.index(extensions), text_body)
        else:
            shape.append(text_body)
    if "paragraphs" in op and isinstance(op["paragraphs"], list):
        paragraphs = [str(x) for x in op["paragraphs"]]
    else:
        paragraphs = str(op.get("text") or "").splitlines() or [""]
    _pptx_replace_txbody(text_body, paragraphs)
    _autofit_edited_pptx_shape(
        shape,
        orig_paras=before,
        slide_root=root,
        slide_w=deck.catalog.slide_w,
        slide_h=deck.catalog.slide_h,
    )


def update_table_cell(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    slide_index, part = deck.slide_at(op["slide_index"])
    root = deck.read(part)
    tables = root.findall(f".//{{{_NS_A}}}tbl")
    table_index = int(op.get("table_index", 0))
    if table_index < 0 or table_index >= len(tables):
        raise ValueError("table_index out of range")
    rows = tables[table_index].findall(f"{{{_NS_A}}}tr")
    row, col = int(op["row"]), int(op["col"])
    if row < 0 or row >= len(rows):
        raise ValueError("table row out of range")
    cells = rows[row].findall(f"{{{_NS_A}}}tc")
    if col < 0 or col >= len(cells):
        raise ValueError("table col out of range")
    text_body = cells[col].find(f"{{{_NS_A}}}txBody")
    if text_body is None:
        text_body = LET.Element(f"{{{_NS_A}}}txBody")
        cells[col].insert(0, text_body)
    _pptx_replace_txbody(text_body, [str(op["text"])])
    deck.write_slide(part, root)
    return {"slide_index": slide_index, "row": row, "col": col}


def set_speaker_notes(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    slide_index, part = deck.slide_at(op["slide_index"])
    _write_notes_slide(deck.parts, part, str(op.get("notes") or ""))
    return {"slide_index": slide_index}
