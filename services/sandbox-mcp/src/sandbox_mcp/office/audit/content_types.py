from __future__ import annotations

import io
import posixpath
import threading
from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.audit.limits import _MAX_AUDIT_RELS
from sandbox_mcp.office.audit.streams import _clear_stream_element, _looks_like_xml_bytes
from sandbox_mcp.office.audit.xml_guard import _SafeXmlGuardStream
from sandbox_mcp.office.audit.xml_guard_limits import _check_xml_name_len, _record_xml_ns
from sandbox_mcp.office.sanitizing.relationships import _local_name, _owner_part_from_rels_path


def _check_element_limits(ct_seen_tags: set[Any], ct_seen_attrs: set[Any], el):
    if el.tag not in ct_seen_tags:
        _check_xml_name_len(el.tag)
        ct_seen_tags.add(el.tag)
        if len(ct_seen_tags) > 256:
            raise ValueError("excessive distinct XML tag names in [Content_Types].xml")
    for ak in el.attrib:
        if ak not in ct_seen_attrs:
            _check_xml_name_len(ak)
            ct_seen_attrs.add(ak)
            if len(ct_seen_attrs) > 256:
                raise ValueError("excessive distinct XML attribute names in [Content_Types].xml")
    loc = _local_name(el.tag)
    return loc


def _note_bad_content_type(bad_cts: list[str], el, ct_val) -> None:
    if any(
        bad in ct_val
        for bad in (
            "word.document.macroenabled",
            "presentation.macroenabled",
            "excel.sheet.macroenabled",
            "macrosheet",
            "dialogsheet",
            "vbaproject",
            "activex",
            "connections+xml",
            "querytable+xml",
        )
    ):
        bad_cts.append(f"ct:{el.get('PartName') or el.get('Extension') or ct_val}")


def _scan_content_types(
    stream: Any,
    deadline: float | None,
    cancel_event: threading.Event | None,
    seen_ns_prefixes: set[str] | None,
    seen_ns_uris: set[str] | None,
    xml_parts: set[str],
    xml_exts: set[str],
    non_xml_parts: set[str],
) -> dict[str, Any]:
    from urllib.parse import unquote

    non_xml_exts: set[str] = set()
    ct_by_part: dict[str, str] = {}
    ct_by_ext: dict[str, str] = {}
    bad_cts: list[str] = []
    has_binary_workbook = False
    if seen_ns_prefixes is None:
        seen_ns_prefixes = set()
    if seen_ns_uris is None:
        seen_ns_uris = set()

    guarded = _SafeXmlGuardStream(stream, deadline=deadline, cancel_event=cancel_event)
    ctx = LET.iterparse(
        guarded,
        events=("start-ns", "end"),
        resolve_entities=False,
        no_network=True,
        dtd_validation=False,
        load_dtd=False,
        huge_tree=False,
        recover=False,
        remove_comments=True,
        remove_pis=True,
    )
    ct_seen_tags: set[Any] = set()
    ct_seen_attrs: set[Any] = set()
    for ev, el in ctx:
        if ev == "start-ns":
            _record_xml_ns(el, seen_ns_prefixes, seen_ns_uris)
            continue
        loc = _check_element_limits(ct_seen_tags, ct_seen_attrs, el)
        if loc in ("Override", "Default"):
            if len(ct_by_part) + len(ct_by_ext) >= _MAX_AUDIT_RELS:
                raise ValueError("excessive [Content_Types].xml entries")
            ct_val = (el.get("ContentType") or "").strip().lower()
            is_xml_ct = ct_val.endswith(("+xml", "/xml")) and ct_val != "image/svg+xml"
            if (
                "excel.sheet.binary" in ct_val
                or "ms-excel.sheet.binary" in ct_val
                or "ms-excel.worksheet" in ct_val
            ):
                has_binary_workbook = True
            _note_bad_content_type(bad_cts, el, ct_val)
            if loc == "Override":
                pn = unquote(el.get("PartName") or "").lstrip("/").lower()
                if pn:
                    ct_by_part[pn] = ct_val
                    (xml_parts if is_xml_ct else non_xml_parts).add(pn)
            else:
                ext = (el.get("Extension") or "").lstrip(".").lower()
                if ext:
                    ct_by_ext[ext] = ct_val
                    (xml_exts if is_xml_ct else non_xml_exts).add(ext)
        _clear_stream_element(el)
    return {
        "xml_parts": xml_parts,
        "xml_exts": xml_exts,
        "non_xml_parts": non_xml_parts,
        "non_xml_exts": non_xml_exts,
        "ct_by_part": ct_by_part,
        "ct_by_ext": ct_by_ext,
        "bad_cts": bad_cts,
        "has_binary_workbook": has_binary_workbook,
    }


def _parse_content_types_stream(
    stream: Any,
    *,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    seen_ns_prefixes: set[str] | None = None,
    seen_ns_uris: set[str] | None = None,
) -> dict[str, Any]:
    """Stream-parse `[Content_Types].xml` in O(1) RAM (entity- & UTF-16-aware, catching M-1 `.xlsb` bypasses)."""

    xml_parts: set[str] = set()
    xml_exts: set[str] = set()
    non_xml_parts: set[str] = set()
    return _scan_content_types(
        stream, deadline, cancel_event, seen_ns_prefixes, seen_ns_uris, xml_parts, xml_exts, non_xml_parts
    )


def _iter_rels_stream(
    stream: Any,
    *,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    seen_ns_prefixes: set[str] | None = None,
    seen_ns_uris: set[str] | None = None,
):
    """Stream-parse an OOXML `.rels` part in O(1) RAM, yielding `(rid, rtype, target, target_mode)`."""
    if seen_ns_prefixes is None:
        seen_ns_prefixes = set()
    if seen_ns_uris is None:
        seen_ns_uris = set()
    guarded = _SafeXmlGuardStream(stream, deadline=deadline, cancel_event=cancel_event)
    ctx = LET.iterparse(
        guarded,
        events=("start-ns", "end"),
        resolve_entities=False,
        no_network=True,
        dtd_validation=False,
        load_dtd=False,
        huge_tree=False,
        recover=False,
        remove_comments=True,
        remove_pis=True,
    )
    rel_seen_tags: set[Any] = set()
    rel_seen_attrs: set[Any] = set()
    for ev, el in ctx:
        if ev == "start-ns":
            _record_xml_ns(el, seen_ns_prefixes, seen_ns_uris)
            continue
        if el.tag not in rel_seen_tags:
            _check_xml_name_len(el.tag)
            rel_seen_tags.add(el.tag)
            if len(rel_seen_tags) > 256:
                raise ValueError("excessive distinct XML tag names in .rels")
        for ak in el.attrib:
            if ak not in rel_seen_attrs:
                _check_xml_name_len(ak)
                rel_seen_attrs.add(ak)
                if len(rel_seen_attrs) > 256:
                    raise ValueError("excessive distinct XML attribute names in .rels")
        if _local_name(el.tag) == "Relationship":
            yield (
                el.get("Id") or "",
                el.get("Type") or "",
                (el.get("Target") or "").strip(),
                (el.get("TargetMode") or "").lower(),
            )
        _clear_stream_element(el)


_SPREADSHEET_REL_SUFFIXES = frozenset(
    {
        "officedocument",
        "worksheet",
        "workbook",
        "table",
        "comments",
        "comment",
        "calcchain",
        "sharedstrings",
        "styles",
        "chartsheet",
    }
)


def _resolve_ooxml_rel_target(owner_part: str | None, raw_target: str) -> str | None:
    from urllib.parse import unquote

    tgt = unquote(raw_target.split("#", 1)[0].strip()).replace("\\", "/")
    if not tgt or "://" in tgt or tgt.startswith("mailto:"):
        return None
    if tgt.startswith("/"):
        return posixpath.normpath(tgt.lstrip("/"))
    base = posixpath.dirname(owner_part) if owner_part else ""
    return posixpath.normpath(posixpath.join(base, tgt))


def _is_allowed_binary_spreadsheet_part(
    resolved_low: str,
    ct_info: dict[str, Any],
    *,
    allow_binary_spreadsheet_parts: bool,
) -> bool:
    """Binary-declared spreadsheet targets may ONLY skip XML parsing when `duke_sheets` actually audited the
    binary workbook (M-1); otherwise `application/octet-stream` worksheets must parse cleanly as XML."""
    if not allow_binary_spreadsheet_parts:
        return False
    ext = posixpath.splitext(resolved_low)[1].lstrip(".").lower()
    ct_val = ct_info["ct_by_part"].get(resolved_low) or ct_info["ct_by_ext"].get(ext, "")
    declared_binary = resolved_low in ct_info["non_xml_parts"] or (
        ext in ct_info["non_xml_exts"] and resolved_low not in ct_info["xml_parts"]
    )
    if not declared_binary:
        return False
    return ct_val.startswith("application/vnd.ms-excel.") or ext == "bin"


def _xml_declared_parts(
    parts: dict[str, bytes],
    *,
    allow_binary_spreadsheet_parts: bool = False,
) -> set[str]:
    """Identify archive parts declared as XML/SpreadsheetML via `[Content_Types].xml` or `.rels` regardless of extension.

    Binary parts like `printerSettings1.bin` and `.odttf` fonts are NOT forced to parse as XML, and binary
    spreadsheet relationship targets (`.xlsb`) skip XML parsing ONLY when `allow_binary_spreadsheet_parts=True` (M-1).
    """
    ct_info: dict[str, Any] = {
        "xml_parts": set(),
        "xml_exts": set(),
        "non_xml_parts": set(),
        "non_xml_exts": set(),
        "ct_by_part": {},
        "ct_by_ext": {},
        "bad_cts": [],
        "has_binary_workbook": False,
    }
    parts_by_low = {k.lower(): v for k, v in parts.items()}
    ct_raw = parts_by_low.get("[content_types].xml")
    if ct_raw:
        try:
            ct_info = _parse_content_types_stream(io.BytesIO(ct_raw))
        except Exception:
            pass
    xml_parts: set[str] = set(ct_info["xml_parts"])
    for pname in parts:
        plow = pname.lower()
        ext = posixpath.splitext(pname)[1].lstrip(".").lower()
        if ext and ext in ct_info["xml_exts"] and plow not in ct_info["non_xml_parts"]:
            xml_parts.add(plow)
    for rpath, rraw in parts.items():
        if not rpath.lower().endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath)
        try:
            for _rid, rtype, tgt, tmode in _iter_rels_stream(io.BytesIO(rraw)):
                if tmode == "external":
                    continue
                rsuffix = rtype.lower().rsplit("/", 1)[-1]
                if rsuffix not in _SPREADSHEET_REL_SUFFIXES:
                    continue
                resolved = _resolve_ooxml_rel_target(owner, tgt)
                if not resolved:
                    continue
                resolved_low = resolved.lower()
                if _is_allowed_binary_spreadsheet_part(
                    resolved_low,
                    ct_info,
                    allow_binary_spreadsheet_parts=allow_binary_spreadsheet_parts,
                ) and not _looks_like_xml_bytes(parts_by_low.get(resolved_low, b"")):
                    continue
                xml_parts.add(resolved_low)
        except Exception:
            pass
    return xml_parts
