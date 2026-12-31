from __future__ import annotations

import json
from typing import Any

import extend_slides

from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.pptx.assets import _prune_unused_brand_logos
from sandbox_mcp.office.pptx.layout_checks import _qa_high_warnings, _safe_audit_pptx_layout
from sandbox_mcp.office.pptx.media import _ensure_pptx_media_content_types, _pptx_slide_rels_xml
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.templates import _pptx_theme_fingerprint
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xml_names import _CT_PPTX_MAIN, _CT_SLIDE, _REL_SLIDE, _REL_SLIDE_MASTER
from sandbox_mcp.office.zip_files.parts import _write_zip_parts
from sandbox_mcp.pptx_builder.provenance_slide import (
    build_provenance_appendix_slide as _build_pptx_prov_slide,
)
from sandbox_mcp.pptx_builder.sections import _normalize_section as _normalize_pptx_section
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme as _resolve_pptx_theme
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template
from sandbox_mcp.pptx_templates.theme_writing import build_ooxml_theme_xml as _build_pptx_theme_xml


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
