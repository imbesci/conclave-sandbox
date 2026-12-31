from __future__ import annotations

import re
from typing import Any

from sandbox_mcp.office.sanitizing.relationships import _local_name

_MAX_XML_TAG_BYTES = 131_072


_MAX_XML_DECL_BYTES = 8_192


_XML_DTD_RE = re.compile(rb"<!\s*(?:doctype|entity)\b", re.IGNORECASE)


_XML_DECL_ENC_RE = re.compile(rb"""\bencoding\s*=\s*["']([^"']{1,40})["']""", re.IGNORECASE)


_ALLOWED_XML_ENCODINGS = frozenset(
    {
        "utf-8",
        "utf8",
        "ascii",
        "us-ascii",
        "utf-16",
        "utf16",
        "utf-16le",
        "utf-16be",
        "utf-16-le",
        "utf-16-be",
    }
)


_XML_QUOTE_DELIM_RE = re.compile(rb"""["'>]""")


_MAX_DISTINCT_XML_TAGS = 2_048


_MAX_DISTINCT_XML_ATTRS = 4_096


_MAX_DISTINCT_XML_NS = 256


_MAX_XML_NS_PREFIX_LEN = 256


_MAX_XML_NS_URI_LEN = 4_096


_MAX_XML_NAME_LEN = 1_024


_MAX_XML_PIS = 10_000


_MAX_ODF_MANIFEST_DOCTYPE_BYTES = 512


_ODF_MANIFEST_DOCTYPE_RE = re.compile(
    rb"""<!DOCTYPE\s+manifest:manifest\s+PUBLIC\s+"""
    rb"""(?:"-//OpenOffice\.org//DTD Manifest 1\.0//EN"|'-//OpenOffice\.org//DTD Manifest 1\.0//EN')\s+"""
    rb"""(?:"Manifest\.dtd"|'Manifest\.dtd')\s*>"""
)


def _check_xml_name_len(raw_name: Any) -> None:
    """H-1: Bound every element/attribute name libxml2 interns, so 49k-character names cannot bloat its `xmlDict`."""
    if not isinstance(raw_name, str):
        return
    if (
        len(raw_name) > _MAX_XML_NS_URI_LEN + _MAX_XML_NAME_LEN + 2
        or len(_local_name(raw_name)) > _MAX_XML_NAME_LEN
    ):
        raise ValueError("oversized XML name")


def _record_xml_ns(
    ns_pair: tuple[str, str],
    seen_ns_prefixes: set[str],
    seen_ns_uris: set[str],
    *,
    cap: int = _MAX_DISTINCT_XML_NS,
) -> None:
    """H-1: Enforce strict bounds on distinct XML namespace prefixes & URIs so libxml2's per-thread `xmlDict`
    cannot leak memory permanently across repeated exports on one event loop."""
    prefix, ns_uri = ns_pair
    if len(prefix) > _MAX_XML_NS_PREFIX_LEN or len(ns_uri) > _MAX_XML_NS_URI_LEN:
        raise ValueError("oversized XML namespace declaration")
    if prefix not in seen_ns_prefixes:
        seen_ns_prefixes.add(prefix)
        if len(seen_ns_prefixes) > cap:
            raise ValueError("excessive distinct XML namespace prefixes")
    if ns_uri not in seen_ns_uris:
        seen_ns_uris.add(ns_uri)
        if len(seen_ns_uris) > cap:
            raise ValueError("excessive distinct XML namespace URIs")
