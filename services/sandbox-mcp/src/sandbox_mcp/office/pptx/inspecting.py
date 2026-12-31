from __future__ import annotations

import json
from typing import Any, Literal

import extend_slides

from sandbox_mcp.office.docx.inspecting import _enforce_inspect_total_budget
from sandbox_mcp.office.limits import MAX_EXPORT_CHARS, MAX_INSPECT_JSON_BYTES, MAX_INSPECT_SLIDES
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts
from sandbox_mcp.office.zip_files.properties import _extract_file_custom_properties
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template


def _describe_slides(data: bytes, max_slides: int, template_only: bool, fmt, bundle) -> dict[str, Any]:
    tinfo_dict: dict[str, Any] | None = None
    if data[:4] == b"PK\x03\x04":
        try:
            tinfo_dict = _inspect_pptx_template(_read_zip_parts(data)).to_inspect_dict(detailed=template_only)
        except Exception:
            tinfo_dict = None

    raw_slides = bundle.get("slides") or []
    truncated = False
    slides_out: list[dict[str, Any]] = []

    if not template_only:
        eff_max_slides = min(max_slides, MAX_INSPECT_SLIDES)
        by_slide: dict[int, list[dict[str, Any]]] = {}
        for blk in bundle.get("blocks") or []:
            srefs = blk.get("sourceRefs") or [{}]
            sref = srefs[0] if srefs else {}
            s_idx = int(sref.get("slideIndex", 0))
            if s_idx >= eff_max_slides:
                truncated = True
                continue
            lst = by_slide.setdefault(s_idx, [])
            if len(lst) >= 50:
                truncated = True
                continue
            content_s = str(blk.get("content", ""))
            if len(content_s) > 1_000:
                content_s = content_s[:1_000]
                truncated = True
            lst.append(
                {
                    "id": blk.get("id"),
                    "type": blk.get("type"),
                    "source_id": sref.get("sourceId"),
                    "part_name": sref.get("partName"),
                    "story": sref.get("story"),
                    "content": content_s,
                }
            )

        if len(raw_slides) > eff_max_slides:
            truncated = True
        tinfo_reserve = (len(json.dumps(tinfo_dict, default=str)) + 512) if tinfo_dict is not None else 0
        slide_char_budget = max(4_000, MAX_INSPECT_JSON_BYTES - min(tinfo_reserve, 24_000) - 4_000)
        used_chars = 0
        for i, s_meta in enumerate(raw_slides[:eff_max_slides]):
            compact_meta = (
                {k: s_meta[k] for k in ("id", "slideIndex", "hidden", "sourcePart") if k in s_meta}
                if isinstance(s_meta, dict)
                else {}
            )
            slide_blocks: list[dict[str, Any]] = []
            for b_item in by_slide.get(i, []):
                b_sz = len(json.dumps(b_item, default=str))
                if used_chars + b_sz > slide_char_budget and (slides_out or slide_blocks):
                    truncated = True
                    break
                slide_blocks.append(b_item)
                used_chars += b_sz
            if used_chars >= slide_char_budget and not slide_blocks and slides_out:
                truncated = True
                break
            slides_out.append({"slide_index": i, "meta": compact_meta, "blocks": slide_blocks})

    out: dict[str, Any] = {
        "family": "powerpoint",
        "format": fmt,
        "processor": "extend-hq/extend-slides",
        "parser_version": bundle.get("parserVersion"),
        "document_id": bundle.get("documentId"),
        "slide_count": len(raw_slides),
        "block_count": len(bundle.get("blocks") or []),
        "slides": slides_out,
        "warnings": (bundle.get("warnings") or [])[:50],
        "file_custom_properties": _extract_file_custom_properties(data, max_items=40),
        "truncated": truncated,
    }
    if tinfo_dict is not None:
        out["template_info"] = tinfo_dict
    return out


def inspect_pptx(
    data: bytes,
    *,
    include_notes: bool = True,
    include_charts: bool = True,
    export_html: bool = False,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    max_slides: int = MAX_INSPECT_SLIDES,
    template_only: bool = False,
) -> dict[str, Any]:
    """Inspect a PowerPoint (`.pptx`/`.potx`/`.ppt`/`.odp`/`.odg`) deck using Extend-HQ `extend_slides`
    with strict total-output budget while preserving `template_info` (M6, M7)."""
    validate_office_input_bounds(data)
    fmt = extend_slides.detect_format(data)
    bundle = extend_slides.parse_bundle(
        data, {"includeNotes": include_notes, "includeCharts": include_charts}
    )

    out = _describe_slides(data, max_slides, template_only, fmt, bundle)
    if export_html and not template_only:
        exported = extend_slides.export(
            {
                "blocks": bundle.get("blocks") or [],
                "assets": bundle.get("assets") or {},
                "tableFormat": table_format,
            }
        )
        raw_html = str(exported.get("content", ""))
        used_now = len(json.dumps(out, default=str))
        avail = max(0, MAX_INSPECT_JSON_BYTES - used_now - 128)
        if len(raw_html) > avail:
            out["exported_html"] = raw_html[:avail]
            out["truncated"] = True
        else:
            out["exported_html"] = raw_html
    return _enforce_inspect_total_budget(out, list_key="slides")


def export_pptx_html(
    data: bytes,
    *,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    include_notes: bool = True,
) -> dict[str, Any]:
    """Extract bounded semantic HTML/tables from PowerPoint via Extend-HQ `extend_slides`."""
    validate_office_input_bounds(data)
    bundle = extend_slides.parse_bundle(data, {"includeNotes": include_notes})
    exported = extend_slides.export(
        {
            "blocks": bundle.get("blocks") or [],
            "assets": bundle.get("assets") or {},
            "tableFormat": table_format,
        }
    )
    content = str(exported.get("content", ""))
    return {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "document_id": bundle.get("documentId"),
        "slide_count": len(bundle.get("slides") or []),
        "content": content[:MAX_EXPORT_CHARS],
        "total_chars": len(content),
        "truncated": len(content) > MAX_EXPORT_CHARS,
    }
