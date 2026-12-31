"""Turns the parts of a new presentation into the finished file, checked by reading it back."""

from __future__ import annotations

import json
from typing import Any

import extend_slides

from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.pptx.assets import _prune_unused_brand_logos
from sandbox_mcp.office.pptx.deck_plan import DeckPlan
from sandbox_mcp.office.pptx.layout_checks import _qa_high_warnings, _safe_audit_pptx_layout
from sandbox_mcp.office.pptx.media import _ensure_pptx_media_content_types
from sandbox_mcp.office.pptx.templates import _pptx_theme_fingerprint
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.zip_files.parts import _write_zip_parts
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template


def tidy_media(parts: dict[str, bytes]) -> None:
    _prune_unused_brand_logos(parts)
    _ensure_pptx_media_content_types(parts)


def zip_deck(parts: dict[str, bytes], made: str) -> bytes:
    raw_bytes = _write_zip_parts(parts)
    if len(raw_bytes) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(
            f"{made} presentation ({len(raw_bytes)} bytes) exceeds maximum Office package size "
            f"({MAX_OFFICE_INPUT_BYTES} bytes); reduce attached image count or resolution"
        )
    return raw_bytes


def finish_new_deck(
    plan: DeckPlan,
    parts: dict[str, bytes],
    theme: DeckTheme,
    template_meta: dict[str, Any],
    **package_options: Any,
) -> tuple[bytes, dict[str, Any]]:
    raw_bytes = zip_deck(parts, "generated")
    theme_meta = {
        **theme.to_metadata_dict(),
        "theme_sig": _pptx_theme_fingerprint(inspect_pptx_template(parts)),
    }
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=plan.title,
        provenance=plan.provenance,
        template=plan.template,
        processor="extend-hq/extend-slides",
        extra_custom_props={
            "ConclaveDeckTheme": json.dumps(theme_meta, separators=(",", ":"), sort_keys=True)
        },
        **package_options,
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    qa_report = _safe_audit_pptx_layout(parts)
    warnings = [*(verified.get("warnings") or []), *plan.warnings, *_qa_high_warnings(qa_report)]
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        **template_meta,
        "qa": qa_report,
        "warnings": warnings[:50],
    }
