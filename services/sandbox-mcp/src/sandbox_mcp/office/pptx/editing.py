from __future__ import annotations

from collections.abc import Callable
from typing import Any

import extend_slides

from sandbox_mcp.office.pptx.deck_edit import DeckEdit
from sandbox_mcp.office.pptx.finishing import zip_deck
from sandbox_mcp.office.pptx.layout_checks import _qa_high_warnings, _safe_audit_pptx_layout
from sandbox_mcp.office.pptx.operations.icons import add_icon
from sandbox_mcp.office.pptx.operations.images import add_image, replace_image
from sandbox_mcp.office.pptx.operations.new_slide import add_slide
from sandbox_mcp.office.pptx.operations.slides import (
    delete_slide,
    duplicate_slide,
    reorder_slides,
    update_theme,
)
from sandbox_mcp.office.pptx.operations.text import (
    replace_text,
    set_speaker_notes,
    update_shape_text,
    update_table_cell,
)
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xlsx.cell_operations import _OpSpec
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds

_OPERATIONS: dict[str, Callable[[DeckEdit, _OpSpec], dict[str, Any]]] = {
    "replace_text": replace_text,
    "update_shape_text": update_shape_text,
    "update_table_cell": update_table_cell,
    "set_speaker_notes": set_speaker_notes,
    "add_slide": add_slide,
    "duplicate_slide": duplicate_slide,
    "delete_slide": delete_slide,
    "reorder_slides": reorder_slides,
    "replace_image": replace_image,
    "add_image": add_image,
    "add_icon": add_icon,
    "update_theme": update_theme,
}


def mutate_pptx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
    pack_template_bytes: bytes | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate a `.pptx` deck with `lxml` namespace preservation (C2), run-level splicing (H6),
    clean `delete_slide` pruning (M2), proper `notesMaster`/notesSlide management (M3),
    MIP preservation (H5), and macro/OLE stripping (M6)."""
    validate_office_input_bounds(data)
    specs = [_OpSpec(i, spec) for i, spec in enumerate(operations)]
    if extend_slides.detect_format(data) != "pptx":
        raise ValueError("in-place mutation requires OOXML .pptx")
    extend_slides.parse_bundle(data, {"includeNotes": True})

    deck = DeckEdit(data, title=title, watermark=provenance.watermark if provenance else "")
    if pack_template_bytes is not None:
        deck.use_slide_pack(pack_template_bytes)
    applied: list[dict[str, Any]] = []
    for spec in specs:
        name = str(spec.get("op") or "").strip().lower()
        operation = _OPERATIONS.get(name)
        if operation is None:
            raise ValueError(
                f"unsupported PowerPoint mutation op: {name}. Supported ops: {', '.join(_OPERATIONS)}"
            )
        deck.list_slides()
        applied.append({"index": spec.index, "op": name, **operation(deck, spec)})
    return _finish_edited_deck(deck, provenance, applied)


def _finish_edited_deck(
    deck: DeckEdit, provenance: DeliverableProvenance | None, applied: list[dict[str, Any]]
) -> tuple[bytes, dict[str, Any]]:
    final_bytes = canonicalize_ooxml_zip(
        zip_deck(deck.parts, "mutated"),
        title=deck.title,
        provenance=provenance,
        template="mutated_pptx",
        processor="extend-hq/extend-slides",
        remove_custom_props={"ConclaveDeckTheme"} if deck.theme_updated else None,
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    deck.list_slides()
    to_audit = (
        None
        if deck.audit_all_slides
        else [i for i, (_, _, part) in enumerate(deck.slides) if part in deck.touched_slides]
    )
    qa_report = _safe_audit_pptx_layout(deck.parts, slide_indices=to_audit)
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "operations_applied": applied,
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        "qa": qa_report,
        "warnings": [
            *(verified.get("warnings") or []),
            *deck.warnings,
            *_qa_high_warnings(qa_report),
        ][:50],
    }
