from __future__ import annotations

from typing import Any

from sandbox_mcp.office.audit.streams import _is_spreadsheet_ns
from sandbox_mcp.office.audit.xml_guard_limits import _MAX_DISTINCT_XML_TAGS, _check_xml_name_len
from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri


class _FirstViolationError(Exception):
    """Internal fast-abort sentinel so streaming audits stop at the first definite violation in O(1) RAM (H-2)."""


def _describe_tag(
    seen_tags: set[Any] | None, tag_cache: dict[Any, tuple[str, str, bool, bool, bool]], raw_tag
):
    if raw_tag not in seen_tags:
        _check_xml_name_len(raw_tag)
        seen_tags.add(raw_tag)
        if len(seen_tags) > _MAX_DISTINCT_XML_TAGS:
            raise ValueError("excessive distinct XML tag names")
    loc = _local_name(raw_tag)
    uri = _ns_uri(raw_tag)
    ulow = uri.lower()
    is_odf_ns = (
        "opendocument" in ulow
        or "calc/ext" in ulow
        or "calcext" in ulow
        or "openoffice" in ulow
        or "libreoffice" in ulow
    )
    cached = (loc, uri, _is_spreadsheet_ns(uri), "wordprocessingml" in ulow, is_odf_ns)
    if len(tag_cache) < 256:
        tag_cache[raw_tag] = cached
    return cached
