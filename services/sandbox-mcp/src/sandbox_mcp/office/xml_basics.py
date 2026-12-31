from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.xml_names import (
    _AUDIT_XML_PARSER,
    _FORMULA_INJECT_PREFIXES,
    _PLAIN_NUMBER_RE,
    _XML_CTRL_RE,
    _XML_PARSER,
)


def strip_xml_ctrl(val: Any) -> str:
    return _XML_CTRL_RE.sub("", str(val))


def _parse_xml(raw: bytes) -> LET._Element:
    return LET.fromstring(raw, parser=_XML_PARSER)


def _parse_audit_xml(raw: bytes) -> LET._Element:
    return LET.fromstring(raw, parser=_AUDIT_XML_PARSER)


def _to_xml_bytes(root: LET._Element) -> bytes:
    return LET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def col_letter(idx_1based: int) -> str:
    out = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def is_number(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def escape_spreadsheet_text(text: str) -> str:
    cleaned = _XML_CTRL_RE.sub("", text)
    if not cleaned:
        return ""
    if _PLAIN_NUMBER_RE.fullmatch(cleaned):
        return cleaned
    if cleaned.startswith(("\t", "\r", "\n")) or cleaned.lstrip(" \t\r\n").startswith(
        _FORMULA_INJECT_PREFIXES
    ):
        return "'" + cleaned
    return cleaned
