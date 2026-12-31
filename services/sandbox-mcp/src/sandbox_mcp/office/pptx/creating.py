from __future__ import annotations

import json
import re
from typing import Any

import extend_slides

from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.pptx.assets import (
    _make_slide_image_asset,
    _prepare_logo_assets,
    _prune_unused_brand_logos,
)
from sandbox_mcp.office.pptx.base_parts import (
    _PPTX_SLIDE_LAYOUT_RELS,
    _PPTX_SLIDE_LAYOUT_XML,
    _PPTX_SLIDE_MASTER_RELS,
    _pptx_slide_master_xml,
)
from sandbox_mcp.office.pptx.inline_edits import _apply_inline_slide_edits
from sandbox_mcp.office.pptx.layout_checks import _qa_high_warnings, _safe_audit_pptx_layout
from sandbox_mcp.office.pptx.media import _REL_IMAGE, _ensure_pptx_media_content_types, _pptx_slide_rels_xml
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.pictures import _clone_edit_warnings
from sandbox_mcp.office.pptx.removing import _remove_slides_and_prune
from sandbox_mcp.office.pptx.slide_parts import _pick_layout_for_section, _read_slide_notes_text
from sandbox_mcp.office.pptx.templates import _pptx_theme_fingerprint, _strip_pptx_template_metadata
from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.xml_names import _CT_PPTX_MAIN, _CT_SLIDE, _REL_SLIDE, _REL_SLIDE_MASTER
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts
from sandbox_mcp.pptx_builder.assets import SlideImageAsset as _PptxSlideImageAsset
from sandbox_mcp.pptx_builder.content_slide import build_modern_content_slide as _build_pptx_modern_slide
from sandbox_mcp.pptx_builder.cover_slide import build_cover_slide as _build_pptx_cover_slide
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide as _build_pptx_divider_slide
from sandbox_mcp.pptx_builder.icons import PackIconContext as _PptxPackIconContext
from sandbox_mcp.pptx_builder.provenance_slide import (
    build_provenance_appendix_slide as _build_pptx_prov_slide,
)
from sandbox_mcp.pptx_builder.sections import _normalize_section as _normalize_pptx_section
from sandbox_mcp.pptx_builder.template_content import (
    build_template_content_slide as _build_pptx_tpl_content_slide,
)
from sandbox_mcp.pptx_builder.template_cover import build_template_cover_slide as _build_pptx_tpl_cover_slide
from sandbox_mcp.pptx_builder.template_cover import (
    build_template_divider_slide as _build_pptx_tpl_divider_slide,
)
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme as _resolve_pptx_theme
from sandbox_mcp.pptx_builder.themes import DeckTheme as _PptxDeckTheme
from sandbox_mcp.pptx_templates.colors import is_dark_color as _is_dark_color
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template
from sandbox_mcp.pptx_templates.layouts import LayoutSpec as _PptxLayoutSpec
from sandbox_mcp.pptx_templates.layouts import TemplateCatalog as _PptxTemplateCatalog
from sandbox_mcp.pptx_templates.part_names import (
    normalize_template_content_types as _normalize_pptx_template_cts,
)
from sandbox_mcp.pptx_templates.slide_cloning import clone_pptx_slide as _clone_pptx_slide
from sandbox_mcp.pptx_templates.slide_cloning import register_new_slide as _register_pptx_slide
from sandbox_mcp.pptx_templates.theme_writing import build_ooxml_theme_xml as _build_pptx_theme_xml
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


def _normalize_sections(raw_sections, img_map, norm_sections: list[dict[str, Any]]) -> None:
    for i, raw_sec in enumerate(raw_sections):
        norm = _normalize_pptx_section(raw_sec)
        has_any = (
            norm["layout_low"] == "section"
            or norm["clone_slide"] is not None
            or bool(norm["bullets"])
            or bool(norm["text"])
            or bool(norm["metrics"])
            or bool(norm["table"])
            or bool(norm["chart"])
            or bool(norm["columns"])
            or bool(norm["icon_items"])
            or bool(norm["steps"])
            or bool(norm["callout"])
            or (i in img_map)
        )
        if not has_any:
            raise ValueError(
                f"slide section {i + 1} ('{norm['heading']}') has no content; provide at least one of: "
                "bullets, text, metrics, table, chart, columns, icon_items, steps, image, callout, clone_slide, or layout='section'"
            )
        norm_sections.append(norm)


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


def _write_built_in_deck(
    title: str,
    provenance: DeliverableProvenance,
    template: str,
    build_warnings: list[str],
    parts,
    deck_theme,
    media_parts: list[tuple[str, bytes]],
    slides: list[tuple[str, str | None, list[tuple[str, str]]]],
) -> tuple[bytes, dict[str, Any]]:
    overrides = [
        f'<Override PartName="/ppt/presentation.xml" ContentType="{_CT_PPTX_MAIN}"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for m_path, m_bytes in media_parts:
        parts[m_path] = m_bytes
    for i, (sxml, _, extra_rels) in enumerate(slides, start=1):
        overrides.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="{_CT_SLIDE}"/>')
        parts[f"ppt/slides/slide{i}.xml"] = sxml.encode()
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = _pptx_slide_rels_xml(extra_rels).encode()

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>' + "".join(overrides) + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )
    sld_ids = "".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, len(slides) + 1))
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f"<p:sldIdLst>{sld_ids}</p:sldIdLst>"
        f'<p:sldSz cx="{deck_theme.slide_w}" cy="{deck_theme.slide_h}" type="screen16x9"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{_REL_SLIDE_MASTER}" Target="slideMasters/slideMaster1.xml"/>'
        + "".join(
            f'<Relationship Id="rId{i + 1}" Type="{_REL_SLIDE}" Target="slides/slide{i}.xml"/>'
            for i in range(1, len(slides) + 1)
        )
        + "</Relationships>"
    )
    parts["[Content_Types].xml"] = content_types.encode()
    parts["_rels/.rels"] = root_rels.encode()
    parts["ppt/presentation.xml"] = pres_xml.encode()
    parts["ppt/_rels/presentation.xml.rels"] = pres_rels.encode()
    _prune_unused_brand_logos(parts)
    _ensure_pptx_media_content_types(parts)

    for i, (_, notes_txt, _) in enumerate(slides, start=1):
        if notes_txt:
            _write_notes_slide(parts, f"ppt/slides/slide{i}.xml", notes_txt)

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
        "theme_applied": deck_theme.name,
        "template_used": False,
        "qa": qa_report,
        "warnings": all_warnings[:50],
    }


def _built_in_theme(
    theme: str | dict[str, Any] | None, brand: dict[str, Any] | None, norm_sections: list[dict[str, Any]]
):
    if any(norm["clone_slide"] is not None for norm in norm_sections):
        raise ValueError("clone_slide requires template_path or template_artifact_id")

    deck_theme = _resolve_pptx_theme(theme, brand=brand)
    theme_xml = _build_pptx_theme_xml(
        name=deck_theme.brand_name or deck_theme.name,
        dk1=deck_theme.bg if deck_theme.is_dark else deck_theme.title,
        lt1=deck_theme.title if deck_theme.is_dark else deck_theme.bg,
        dk2=deck_theme.surface if deck_theme.is_dark else deck_theme.table_hdr_bg,
        lt2=deck_theme.text if deck_theme.is_dark else deck_theme.surface,
        accents=deck_theme.chart_palette,
        major_font=deck_theme.heading_font,
        minor_font=deck_theme.body_font,
    )
    return deck_theme, theme_xml


def _append_provenance_slide(
    title: str,
    provenance: DeliverableProvenance,
    total_slides,
    slide_footer_wm,
    deck_theme,
    slide_cursor,
    slides: list[tuple[str, str | None, list[tuple[str, str]]]],
) -> None:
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
    )
    slides.append((prov_xml, None, prov_rels))


def create_pptx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "ic_memo_pptx",
    theme: str | dict[str, Any] | None = None,
    brand: dict[str, Any] | None = None,
    template_bytes: bytes | None = None,
    logo_bytes: bytes | None = None,
    logo_dark_bytes: bytes | None = None,
    slide_images: dict[int, bytes] | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    include_provenance_slide: bool = False,
    kicker: str | None = None,
    skip_cover: bool = False,
) -> tuple[bytes, dict[str, Any]]:
    """Create a corporate or executive OOXML `.pptx` deck supporting corporate `.pptx`/`.potx` template
    inheritance, custom Brand Kits, vector icons, logos, images, charts, tables, and Extend-HQ verification."""
    raw_sections = (
        list(sections)
        if sections is not None
        else (
            []
            if tables
            else [
                {"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}
            ]
        )
    )
    img_map = slide_images or {}
    norm_sections: list[dict[str, Any]] = []
    _normalize_sections(raw_sections, img_map, norm_sections)

    extra_tables = list(tables or [])
    omit_cover = bool(skip_cover) or (bool(norm_sections) and norm_sections[0]["clone_slide"] == 0)
    total_slides = (
        (0 if omit_cover else 1)
        + len(norm_sections)
        + len(extra_tables)
        + (1 if include_provenance_slide else 0)
    )
    if total_slides <= 0:
        raise ValueError("presentation must contain at least one slide")
    date_label = str(provenance.generated_at or "").split("T")[0] or "Conclave"
    slide_footer_wm = f"CONCLAVE VERIFIED · {date_label}"
    cover_kicker = (
        kicker or ("INVESTMENT COMMITTEE MEMORANDUM" if template == "ic_memo_pptx" else "EXECUTIVE BRIEFING")
    ).strip()
    cover_notes = "\n".join(
        [
            f"Conclave Provenance — {provenance.watermark}",
            f"Space: {provenance.space_id} (Epoch {provenance.epoch})",
            f"Task: {provenance.task_id} · Root: {provenance.root_task_id}",
            f"Generated (UTC): {provenance.generated_at}",
            *([f"Sources: {', '.join(provenance.sources[:12])}"] if provenance.sources else []),
        ]
    )

    layouts_used: list[str] = []
    build_warnings: list[str] = []

    if template_bytes is not None:
        parts, cat, deck_theme = _open_template(theme, brand, template_bytes)

        logo_light, logo_dark = _prepare_logo_assets(
            parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes
        )
        orig_ordered = _pptx_ordered_slide_parts(parts)
        pack_icon_ctx = _PptxPackIconContext(src_parts=parts, icons=list(cat.icons)) if cat.icons else None
        media_counter = [
            max(
                (
                    int(m.group(1))
                    for p in parts
                    if (
                        m := re.fullmatch(
                            r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)",
                            p,
                            re.IGNORECASE,
                        )
                    )
                ),
                default=0,
            )
        ]

        slide_cursor = 1
        if not omit_cover:
            cov_lay = (
                cat.pick_layout(prefer_roles=("blank", "cover", "title_only"))
                if cat.styling_mode == "slide_shapes"
                else cat.pick_layout(prefer_roles=("cover", "title_only", "blank"))
            )
            assert cov_lay is not None
            cov_dark = _is_dark_color(cov_lay.bg_hex) if cov_lay.bg_hex else deck_theme.is_dark
            cov_logo = (logo_dark or logo_light) if cov_dark else (logo_light or logo_dark)
            sxml, rels = _build_pptx_tpl_cover_slide(
                layout=cov_lay,
                title=title,
                subtitle=subtitle,
                date_label=date_label,
                watermark=slide_footer_wm,
                theme=deck_theme,
                kicker=cover_kicker,
                logo=cov_logo,
                warnings=build_warnings,
            )
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=cov_lay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            _write_notes_slide(parts, spart, cover_notes)
            layouts_used.append(cov_lay.name)
            slide_cursor += 1

        sec_divider_idx = 0
        for sec_idx, norm in enumerate(norm_sections):
            if norm["clone_slide"] is not None:
                _clone_template_slide(
                    raw_sections,
                    img_map,
                    norm,
                    omit_cover,
                    cover_notes,
                    layouts_used,
                    build_warnings,
                    parts,
                    orig_ordered,
                    sec_idx,
                )
                slide_cursor += 1
                continue

            if norm["layout_low"] == "section":
                sec_divider_idx += 1
                div_lay = (
                    cat.pick_layout(prefer_roles=("blank", "section", "cover", "title_only"))
                    if cat.styling_mode == "slide_shapes"
                    else cat.pick_layout(
                        name_or_role=norm["layout"], prefer_roles=("section", "cover", "title_only", "blank")
                    )
                )
                assert div_lay is not None
                div_dark = _is_dark_color(div_lay.bg_hex) if div_lay.bg_hex else deck_theme.is_dark
                div_logo = (logo_dark or logo_light) if div_dark else (logo_light or logo_dark)
                sxml, rels = _build_pptx_tpl_divider_slide(
                    layout=div_lay,
                    section_num=sec_divider_idx,
                    heading=norm["heading"],
                    subtitle=norm["subtitle"] or norm["text"],
                    watermark=slide_footer_wm,
                    theme=deck_theme,
                    logo=div_logo,
                    warnings=build_warnings,
                )
                spart, _ = _register_pptx_slide(
                    parts,
                    sxml.encode(),
                    layout_part=div_lay.part,
                    extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
                )
                if norm["notes"]:
                    _write_notes_slide(parts, spart, norm["notes"])
                layouts_used.append(div_lay.name)
                slide_cursor += 1
                continue

            s_img = _make_slide_image_asset(img_map.get(sec_idx), norm["image"])
            clay = _pick_layout_for_section(cat, norm, has_image=(s_img is not None), warnings=build_warnings)
            assert clay is not None
            slide_media: list[tuple[str, bytes]] = []
            c_dark = _is_dark_color(clay.bg_hex) if clay.bg_hex else deck_theme.is_dark
            c_logo = (logo_dark or logo_light) if c_dark else (logo_light or logo_dark)
            sxml, rels = _build_pptx_tpl_content_slide(
                layout=clay,
                section=norm,
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=slide_media,
                media_counter=media_counter,
                logo=c_logo,
                slide_image=s_img,
                custom_fonts=custom_fonts,
                styling_mode=cat.styling_mode,
                warnings=build_warnings,
                pack_icon_ctx=pack_icon_ctx,
            )
            for m_path, m_bytes in slide_media:
                parts[m_path] = m_bytes
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=clay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            if norm["notes"]:
                _write_notes_slide(parts, spart, norm["notes"])
            layouts_used.append(clay.name)
            slide_cursor += 1

        for tbl in extra_tables:
            tname = str(tbl.get("name") or tbl.get("heading") or tbl.get("title") or "Key Metrics")
            tlay = (
                cat.pick_layout(prefer_roles=("blank", "title_only", "content"))
                if cat.styling_mode == "slide_shapes"
                else cat.pick_layout(prefer_roles=("title_only", "content", "blank"))
            )
            assert tlay is not None
            slide_media = []
            t_dark = _is_dark_color(tlay.bg_hex) if tlay.bg_hex else deck_theme.is_dark
            sxml, rels = _build_pptx_tpl_content_slide(
                layout=tlay,
                section={
                    "heading": tname,
                    "kicker": str(tbl.get("kicker") or "DATA SUMMARY"),
                    "subtitle": str(tbl.get("subtitle") or ""),
                    "table": tbl,
                },
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=slide_media,
                media_counter=media_counter,
                logo=(logo_dark or logo_light) if t_dark else (logo_light or logo_dark),
                custom_fonts=custom_fonts,
                styling_mode=cat.styling_mode,
                warnings=build_warnings,
                pack_icon_ctx=pack_icon_ctx,
            )
            for m_path, m_bytes in slide_media:
                parts[m_path] = m_bytes
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=tlay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            if tbl.get("notes"):
                _write_notes_slide(parts, spart, str(tbl["notes"]))
            layouts_used.append(tlay.name)
            slide_cursor += 1

        if include_provenance_slide:
            _add_provenance_slide(
                title,
                provenance,
                total_slides,
                slide_footer_wm,
                layouts_used,
                parts,
                cat,
                deck_theme,
                slide_cursor,
            )

        return _finish_template_deck(
            title,
            provenance,
            template,
            template_bytes,
            layouts_used,
            build_warnings,
            parts,
            deck_theme,
            orig_ordered,
            pack_icon_ctx,
        )

    deck_theme, theme_xml = _built_in_theme(theme, brand, norm_sections)

    parts = {
        "ppt/slideMasters/slideMaster1.xml": _pptx_slide_master_xml(is_dark=deck_theme.is_dark).encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _PPTX_SLIDE_MASTER_RELS.encode(),
        "ppt/slideLayouts/slideLayout1.xml": _PPTX_SLIDE_LAYOUT_XML.encode(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _PPTX_SLIDE_LAYOUT_RELS.encode(),
        "ppt/theme/theme1.xml": theme_xml.encode(),
    }
    logo_light, logo_dark = _prepare_logo_assets(
        parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes
    )
    cover_logo = logo_dark or logo_light
    content_logo = (logo_dark or logo_light) if deck_theme.is_dark else (logo_light or logo_dark)

    media_parts: list[tuple[str, bytes]] = []
    media_counter = [0]
    slides: list[tuple[str, str | None, list[tuple[str, str]]]] = []

    slide_cursor = 1
    if not omit_cover:
        cov_xml, cov_rels = _build_pptx_cover_slide(
            title=title,
            subtitle=subtitle,
            date_label=date_label,
            watermark=slide_footer_wm,
            theme=deck_theme,
            kicker=cover_kicker,
            logo=cover_logo,
        )
        slides.append((cov_xml, cover_notes, cov_rels))
        slide_cursor += 1

    sec_divider_idx = 0
    for sec_idx, norm in enumerate(norm_sections):
        if norm["layout_low"] == "section":
            sec_divider_idx += 1
            sxml, rels = _build_pptx_divider_slide(
                section_num=sec_divider_idx,
                heading=norm["heading"],
                subtitle=norm["subtitle"] or norm["text"],
                watermark=slide_footer_wm,
                theme=deck_theme,
                logo=cover_logo,
            )
            slides.append((sxml, norm["notes"], rels))
        else:
            s_img = _make_slide_image_asset(img_map.get(sec_idx), norm["image"])
            sxml, rels = _build_pptx_modern_slide(
                section=norm,
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=media_parts,
                media_counter=media_counter,
                logo=content_logo,
                slide_image=s_img,
                custom_fonts=custom_fonts,
                warnings=build_warnings,
            )
            slides.append((sxml, norm["notes"], rels))
        slide_cursor += 1

    for tbl in extra_tables:
        tname = str(tbl.get("name") or tbl.get("heading") or tbl.get("title") or "Key Metrics")
        sxml, rels = _build_pptx_modern_slide(
            section={
                "heading": tname,
                "kicker": str(tbl.get("kicker") or "DATA SUMMARY"),
                "subtitle": str(tbl.get("subtitle") or ""),
                "table": tbl,
            },
            deck_title=title,
            slide_num=slide_cursor,
            total_slides=total_slides,
            watermark=slide_footer_wm,
            theme=deck_theme,
            media_out=media_parts,
            media_counter=media_counter,
            logo=content_logo,
            custom_fonts=custom_fonts,
        )
        slides.append((sxml, str(tbl["notes"]) if tbl.get("notes") else None, rels))
        slide_cursor += 1

    if include_provenance_slide:
        _append_provenance_slide(
            title, provenance, total_slides, slide_footer_wm, deck_theme, slide_cursor, slides
        )

    return _write_built_in_deck(
        title, provenance, template, build_warnings, parts, deck_theme, media_parts, slides
    )
