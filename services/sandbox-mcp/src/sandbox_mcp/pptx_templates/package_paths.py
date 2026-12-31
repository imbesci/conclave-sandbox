from __future__ import annotations

import posixpath

from lxml import etree as LET

from sandbox_mcp.pptx_templates.xml_names import _XML_PARSER

_DEFAULT_OFFICE_ACCENTS = frozenset(
    {
        "4F81BD",
        "C0504D",
        "9BBB59",
        "8064A2",
        "4BACC6",
        "F79646",
        "4472C4",
        "5B9BD5",
        "ED7D31",
        "A5A5A5",
        "FFC000",
        "70AD47",
        "156082",
        "E97132",
        "196B24",
        "0F9ED5",
        "A02B93",
        "4EA72E",
    }
)


_SYS_CLR_DEFAULTS = {
    "window": "FFFFFF",
    "windowtext": "000000",
    "btnface": "F0F0F0",
    "btntext": "000000",
    "highlight": "2563EB",
    "highlighttext": "FFFFFF",
}


_CLR_SCHEME_SLOTS = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)


def _parse_xml(raw: bytes) -> LET._Element:
    return LET.fromstring(raw, parser=_XML_PARSER)


def _to_xml_bytes(root: LET._Element) -> bytes:
    return LET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _resolve_target(owner_part: str, target: str) -> str:
    tgt = (target or "").split("#", 1)[0].strip()
    if not tgt:
        return ""
    if tgt.startswith("/"):
        norm = posixpath.normpath(tgt.lstrip("/"))
    else:
        norm = posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), tgt))
    if norm.startswith("..") or norm == ".":
        return ""
    return norm


def _resolve_part_key(parts: dict[str, bytes], owner_part: str, target: str) -> str:
    """Resolve an OPC relationship target against `parts` (supporting raw `%20` names, percent-decoded
    names, and OPC case-insensitive matching)."""
    from urllib.parse import unquote

    raw = _resolve_target(owner_part, target)
    if raw and raw in parts:
        return raw
    decoded = _resolve_target(owner_part, unquote(target or ""))
    if decoded and decoded in parts:
        return decoded
    lower_map = {k.lower(): k for k in parts}
    for cand in (raw, decoded):
        if cand and cand.lower() in lower_map:
            return lower_map[cand.lower()]
    return ""


def _rel_path_for(part_path: str) -> str:
    return f"{posixpath.dirname(part_path)}/_rels/{posixpath.basename(part_path)}.rels"


def _rel_target_between(from_part: str, to_part: str) -> str:
    return posixpath.relpath(to_part, posixpath.dirname(from_part))
