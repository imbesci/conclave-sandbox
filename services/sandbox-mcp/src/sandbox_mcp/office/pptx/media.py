from __future__ import annotations

import posixpath

from sandbox_mcp.office.pptx.slide_xml import _xml_esc_attr
from sandbox_mcp.pptx_templates.part_names import ensure_default_content_type as _ensure_pptx_default_ct

_REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _pptx_slide_rels_xml(extra_image_rels: list[tuple[str, str]] | None = None) -> str:
    extra = "".join(
        f'<Relationship Id="{_xml_esc_attr(rid)}" Type="{_REL_IMAGE}" Target="{_xml_esc_attr(tgt)}"/>'
        for rid, tgt in (extra_image_rels or [])
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        f"{extra}"
        "</Relationships>"
    )


def _ensure_pptx_media_content_types(parts: dict[str, bytes]) -> None:
    """Register PNG/JPEG/SVG/GIF Default ContentTypes whenever corresponding media files exist in `ppt/media/`."""
    exts = {posixpath.splitext(k)[1].lstrip(".").lower() for k in parts if k.startswith("ppt/media/")}
    if "png" in exts:
        _ensure_pptx_default_ct(parts, "png", "image/png")
    if "jpg" in exts:
        _ensure_pptx_default_ct(parts, "jpg", "image/jpeg")
    if "jpeg" in exts:
        _ensure_pptx_default_ct(parts, "jpeg", "image/jpeg")
    if "svg" in exts:
        _ensure_pptx_default_ct(parts, "svg", "image/svg+xml")
    if "gif" in exts:
        _ensure_pptx_default_ct(parts, "gif", "image/gif")
