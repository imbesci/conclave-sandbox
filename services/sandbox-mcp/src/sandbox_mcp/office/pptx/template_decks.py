from __future__ import annotations

import json
from typing import Any

import extend_slides

from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.pptx.assets import _prune_unused_brand_logos
from sandbox_mcp.office.pptx.inline_edits import _apply_inline_slide_edits
from sandbox_mcp.office.pptx.layout_checks import _qa_high_warnings, _safe_audit_pptx_layout
from sandbox_mcp.office.pptx.media import _REL_IMAGE, _ensure_pptx_media_content_types
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.pictures import _clone_edit_warnings
from sandbox_mcp.office.pptx.removing import _remove_slides_and_prune
from sandbox_mcp.office.pptx.slide_parts import _read_slide_notes_text
from sandbox_mcp.office.pptx.templates import _pptx_theme_fingerprint, _strip_pptx_template_metadata
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts
from sandbox_mcp.pptx_builder.assets import SlideImageAsset as _PptxSlideImageAsset
from sandbox_mcp.pptx_builder.content_slide import build_modern_content_slide as _build_pptx_modern_slide
from sandbox_mcp.pptx_builder.icons import PackIconContext as _PptxPackIconContext
from sandbox_mcp.pptx_builder.provenance_slide import (
    build_provenance_appendix_slide as _build_pptx_prov_slide,
)
from sandbox_mcp.pptx_builder.template_content import (
    build_template_content_slide as _build_pptx_tpl_content_slide,
)
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme as _resolve_pptx_theme
from sandbox_mcp.pptx_builder.themes import DeckTheme as _PptxDeckTheme
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template
from sandbox_mcp.pptx_templates.layouts import LayoutSpec as _PptxLayoutSpec
from sandbox_mcp.pptx_templates.layouts import TemplateCatalog as _PptxTemplateCatalog
from sandbox_mcp.pptx_templates.part_names import (
    normalize_template_content_types as _normalize_pptx_template_cts,
)
from sandbox_mcp.pptx_templates.slide_cloning import clone_pptx_slide as _clone_pptx_slide
from sandbox_mcp.pptx_templates.slide_cloning import register_new_slide as _register_pptx_slide
from sandbox_mcp.pptx_templates.theme_writing import update_pptx_theme_part as _update_pptx_theme_part


def _build_content_slide(
    *,
    heading: str,
    text: str | None = None,
    bullets: list[str] | None = None,
    table: dict[str, Any] | None = None,
    watermark: str = "",
    section: dict[str, Any] | None = None,
    deck_title: str = "",
    slide_num: int = 0,
    total_slides: int = 0,
    theme_name: str | dict[str, Any] | None = None,
    brand: dict[str, Any] | None = None,
    template_catalog: _PptxTemplateCatalog | None = None,
    template_layout: _PptxLayoutSpec | None = None,
    saved_theme: _PptxDeckTheme | None = None,
    slide_image: _PptxSlideImageAsset | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    pack_icon_ctx: _PptxPackIconContext | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    sec = dict(section) if isinstance(section, dict) else {}
    if heading and not sec.get("heading") and not sec.get("title"):
        sec["heading"] = heading
    if text is not None and not sec.get("text"):
        sec["text"] = text
    if bullets is not None and not sec.get("bullets"):
        sec["bullets"] = list(bullets)
    if table is not None and not sec.get("table"):
        sec["table"] = table
    resolved = _resolve_pptx_theme(
        theme_name, brand=brand, template_catalog=template_catalog, saved_theme=saved_theme
    )
    if template_layout is not None:
        return _build_pptx_tpl_content_slide(
            layout=template_layout,
            section=sec,
            deck_title=deck_title or heading,
            slide_num=slide_num,
            total_slides=total_slides,
            watermark=watermark,
            theme=resolved,
            media_out=media_out if media_out is not None else [],
            media_counter=media_counter if media_counter is not None else [0],
            slide_image=slide_image,
            styling_mode=template_catalog.styling_mode if template_catalog is not None else "theme_master",
            warnings=warnings,
            pack_icon_ctx=pack_icon_ctx,
        )
    return _build_pptx_modern_slide(
        section=sec,
        deck_title=deck_title or heading,
        slide_num=slide_num,
        total_slides=total_slides,
        watermark=watermark,
        theme=resolved,
        media_out=media_out if media_out is not None else [],
        media_counter=media_counter if media_counter is not None else [0],
        slide_image=slide_image,
        pack_icon_ctx=pack_icon_ctx,
        warnings=warnings,
    )


def _open_template(
    theme: str | dict[str, Any] | None, brand: dict[str, Any] | None, template_bytes: bytes | None
):
    validate_office_input_bounds(template_bytes)
    if template_bytes[:4] != b"PK\x03\x04":
        raise ValueError("corporate template must be an OOXML .pptx or .potx file")
    parts = _read_zip_parts(template_bytes)
    if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
        raise ValueError("corporate template is missing ppt/presentation.xml")
    _sanitize_ooxml_parts(parts)
    _normalize_pptx_template_cts(parts)

    cat = _inspect_pptx_template(parts)
    if not cat.layouts:
        raise ValueError("corporate template contains no slide layouts")
    deck_theme = _resolve_pptx_theme(theme, brand=brand, template_catalog=cat)
    if isinstance(brand, dict) and brand.get("update_template_theme"):
        _update_pptx_theme_part(
            parts,
            colors=brand.get("colors") if isinstance(brand.get("colors"), dict) else None,
            heading_font=deck_theme.heading_font,
            body_font=deck_theme.body_font,
            theme_name=deck_theme.brand_name or deck_theme.name,
        )
    return parts, cat, deck_theme


def _clone_template_slide(
    raw_sections,
    img_map,
    norm,
    omit_cover,
    cover_notes,
    layouts_used: list[str],
    build_warnings: list[str],
    parts,
    orig_ordered,
    sec_idx,
) -> None:
    c_idx = int(norm["clone_slide"])
    if not (0 <= c_idx < len(orig_ordered)):
        raise ValueError(
            f"clone_slide index {c_idx} out of range (template has {len(orig_ordered)} slide(s))"
        )
    src_part = orig_ordered[c_idx][2]
    spart, _ = _clone_pptx_slide(parts, src_part, copy_notes=(norm["notes"] is None))
    edit_report = _apply_inline_slide_edits(
        parts,
        spart,
        replacements=norm["replacements"],
        shape_updates=norm["shape_updates"],
        table_updates=norm["table_updates"],
        replace_image_bytes=img_map.get(sec_idx),
    )
    raw_sec_obj = (
        raw_sections[sec_idx]
        if sec_idx < len(raw_sections) and isinstance(raw_sections[sec_idx], dict)
        else {}
    )
    ignored = [
        k
        for k in (
            "heading",
            "title",
            "bullets",
            "text",
            "metrics",
            "chart",
            "table",
            "columns",
            "icon_items",
            "steps",
            "callout",
        )
        if raw_sec_obj.get(k)
    ]
    build_warnings.extend(
        _clone_edit_warnings(
            f"section {sec_idx + 1} (clone_slide={c_idx})", edit_report, ignored_fields=ignored
        )
    )
    if norm["notes"]:
        _write_notes_slide(parts, spart, norm["notes"])
    elif sec_idx == 0 and omit_cover:
        existing_notes = _read_slide_notes_text(parts, spart)
        combined_notes = f"{existing_notes}\n\n{cover_notes}" if existing_notes else cover_notes
        _write_notes_slide(parts, spart, combined_notes)
    layouts_used.append(f"clone:{c_idx}")


def _add_provenance_slide(
    title: str,
    provenance: DeliverableProvenance,
    total_slides,
    slide_footer_wm,
    layouts_used: list[str],
    parts,
    cat,
    deck_theme,
    slide_cursor,
) -> None:
    play = (
        cat.pick_layout(prefer_roles=("blank", "title_only", "content"))
        if cat.styling_mode == "slide_shapes"
        else cat.pick_layout(prefer_roles=("title_only", "content", "blank"))
    )
    assert play is not None
    prov_xml, prov_rels = _build_pptx_prov_slide(
        space_id=provenance.space_id,
        epoch=provenance.epoch,
        task_id=provenance.task_id,
        root_task_id=provenance.root_task_id,
        generated_at=provenance.generated_at,
        sources=list(provenance.sources or []),
        deck_title=title,
        slide_num=slide_cursor,
        total_slides=total_slides,
        watermark=slide_footer_wm,
        theme=deck_theme,
        template_layout=play,
        styling_mode=cat.styling_mode,
    )
    _register_pptx_slide(
        parts,
        prov_xml.encode(),
        layout_part=play.part,
        extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in prov_rels],
    )
    layouts_used.append(play.name)


def _finish_template_deck(
    title: str,
    provenance: DeliverableProvenance,
    template: str,
    template_bytes: bytes | None,
    layouts_used: list[str],
    build_warnings: list[str],
    parts,
    deck_theme,
    orig_ordered,
    pack_icon_ctx,
) -> tuple[bytes, dict[str, Any]]:
    _remove_slides_and_prune(parts, orig_ordered)
    _strip_pptx_template_metadata(parts)
    _prune_unused_brand_logos(parts)
    _ensure_pptx_media_content_types(parts)
    raw_bytes = _write_zip_parts(parts)
    if len(raw_bytes) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(
            f"generated presentation ({len(raw_bytes)} bytes) exceeds maximum Office package size "
            f"({MAX_OFFICE_INPUT_BYTES} bytes); reduce attached image count or resolution"
        )
    theme_meta_dict = {
        **deck_theme.to_metadata_dict(),
        "theme_sig": _pptx_theme_fingerprint(_inspect_pptx_template(parts)),
    }
    theme_meta_json = json.dumps(theme_meta_dict, separators=(",", ":"), sort_keys=True)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template=template,
        processor="extend-hq/extend-slides",
        preserve_from_original=template_bytes,
        strip_source_metadata=True,
        extra_custom_props={"ConclaveDeckTheme": theme_meta_json},
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    qa_report = _safe_audit_pptx_layout(parts)
    all_warnings = [*(verified.get("warnings") or []), *build_warnings, *_qa_high_warnings(qa_report)]
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        "theme_applied": deck_theme.name[:64],
        "template_used": True,
        "layouts_used": [lu[:80] for lu in layouts_used[:40]],
        **(
            {"pack_icons_used": pack_icon_ctx.used_icons[:40]}
            if pack_icon_ctx and pack_icon_ctx.used_icons
            else {}
        ),
        "qa": qa_report,
        "warnings": all_warnings[:50],
    }
