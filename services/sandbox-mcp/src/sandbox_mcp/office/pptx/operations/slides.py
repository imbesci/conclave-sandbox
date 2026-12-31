from __future__ import annotations

from typing import Any

from sandbox_mcp.office.pptx.deck_edit import DeckEdit
from sandbox_mcp.office.pptx.inline_edits import _apply_inline_slide_edits
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.pictures import _clone_edit_warnings
from sandbox_mcp.office.pptx.removing import _remove_slide_and_prune
from sandbox_mcp.office.pptx.text_edits import _extract_op_image_bytes
from sandbox_mcp.office.xlsx.cell_operations import _OpSpec
from sandbox_mcp.office.xml_basics import _to_xml_bytes
from sandbox_mcp.office.xml_names import _NS_P
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template
from sandbox_mcp.pptx_templates.slide_cloning import clone_pptx_slide
from sandbox_mcp.pptx_templates.template_parts import _remove_section_lst
from sandbox_mcp.pptx_templates.theme_writing import update_pptx_theme_part


def duplicate_slide(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    source_index, source_part = deck.slide_at(op["slide_index"])
    insert_at = op.get("insert_at")
    new_part, _ = clone_pptx_slide(
        deck.parts,
        source_part,
        insert_at=int(insert_at) if insert_at is not None else (source_index + 1),
        copy_notes=bool(op.get("copy_notes", op.get("notes") is None)),
        preserve_slide_links=True,
    )
    edit_report = _apply_inline_slide_edits(
        deck.parts,
        new_part,
        replacements=op.get("replacements"),
        shape_updates=op.get("shape_updates"),
        table_updates=op.get("table_updates"),
        replace_image_bytes=_extract_op_image_bytes(op, "duplicate_slide"),
    )
    deck.warnings.extend(_clone_edit_warnings(f"op {op.index} (duplicate_slide={source_index})", edit_report))
    if op.get("notes") is not None:
        _write_notes_slide(deck.parts, new_part, str(op["notes"]))
    deck.touched_slides.add(new_part)
    return {"source_slide_index": source_index, "slide_part": new_part, "edits": edit_report}


def delete_slide(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    slide_index, _ = deck.slide_at(op["slide_index"])
    if len(deck.slides) <= 1:
        raise ValueError("cannot delete the last remaining slide")
    slide_id, rel_id, part = deck.slides[slide_index]
    _remove_slide_and_prune(deck.parts, slide_id, rel_id, part)
    deck.touched_slides.discard(part)
    return {"deleted_slide_index": slide_index}


def reorder_slides(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    new_order = [int(i) for i in op["order"]]
    if sorted(new_order) != list(range(len(deck.slides))):
        raise ValueError("reorder_slides order must be a permutation of 0..slide_count-1")
    presentation = deck.read("ppt/presentation.xml")
    slide_list = presentation.find(f"{{{_NS_P}}}sldIdLst")
    if slide_list is not None:
        entries = list(slide_list.findall(f"{{{_NS_P}}}sldId"))
        for entry in entries:
            slide_list.remove(entry)
        for i in new_order:
            slide_list.append(entries[i])
    _remove_section_lst(presentation)
    deck.parts["ppt/presentation.xml"] = _to_xml_bytes(presentation)
    deck.audit_all_slides = True
    return {"order": new_order}


def update_theme(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    theme_part = update_pptx_theme_part(
        deck.parts,
        colors=op.get("colors") if isinstance(op.get("colors"), dict) else None,
        heading_font=str(op["heading_font"]) if op.get("heading_font") else None,
        body_font=str(op["body_font"]) if op.get("body_font") else None,
        theme_name=str(op["theme_name"]) if op.get("theme_name") else None,
    )
    deck.catalog = inspect_pptx_template(deck.parts)
    deck.saved_theme = None
    deck.theme_updated = True
    deck.audit_all_slides = True
    return {"theme_part": theme_part}
