from __future__ import annotations

from typing import Any

import extend_slides

from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts
from sandbox_mcp.pptx_render.slides import render_pptx_slides as _render_pptx_slides
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template
from sandbox_mcp.pptx_templates.part_names import (
    normalize_template_content_types as _normalize_pptx_template_cts,
)


def inspect_pptx_template_bytes(data: bytes, *, filename: str | None = None) -> dict[str, Any]:
    """Safely validate and extract a corporate `.pptx`/`.potx` template catalog (theme, layouts, sample slides,
    and accessibility-labeled corporate icons) for slide pack indexing and inspection."""
    validate_office_input_bounds(data)
    if data[:4] != b"PK\x03\x04":
        raise ValueError("slide pack template must be an OOXML .pptx or .potx file")
    parts = _read_zip_parts(data)
    if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
        raise ValueError("slide pack template is missing ppt/presentation.xml")
    _sanitize_ooxml_parts(parts)
    _normalize_pptx_template_cts(parts)
    cat = _inspect_pptx_template(parts)
    return cat.to_inspect_dict(detailed=True)


def preview_pptx_slides(
    data: bytes,
    *,
    filename: str | None = None,
    slides: list[int] | None = None,
    max_slides: int = 6,
    width_px: int = 1200,
    include_qa: bool = True,
) -> dict[str, Any]:
    """Validate and visually render `.pptx`/`.potx` slides to PNG/JPEG images plus geometric/visual QA report."""
    validate_office_input_bounds(data)
    if data[:4] != b"PK\x03\x04":
        raise ValueError("slide preview requires an OOXML .pptx or .potx file")
    fmt = extend_slides.detect_format(data)
    if fmt != "pptx":
        raise ValueError("slide preview requires an OOXML .pptx or .potx file")
    return _render_pptx_slides(
        data,
        slide_indices=slides,
        max_slides=max_slides,
        width_px=width_px,
        include_qa=include_qa,
    )
