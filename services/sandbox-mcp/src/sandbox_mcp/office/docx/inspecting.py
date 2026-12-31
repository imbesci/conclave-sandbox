from __future__ import annotations

import json
import re
from typing import Any, Literal

import extend_pages
from lxml import etree as LET

from sandbox_mcp.office.limits import (
    MAX_EXPORT_CHARS,
    MAX_INSPECT_COMMENTS,
    MAX_INSPECT_JSON_BYTES,
    MAX_INSPECT_REVISIONS,
)
from sandbox_mcp.office.xml_names import _NS_MC, _NS_W
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.properties import _extract_file_custom_properties


def _body_index_from_block_id(block_id: str) -> int | None:
    m = re.search(r"/word/document\.xml/body/(\d+)$", block_id)
    return int(m.group(1)) if m else None


def _docx_body_blocks(body: LET._Element) -> list[LET._Element]:
    """Collect Word body content blocks matching `extend_pages`'s exact `/body/<N>` numbering (C3, N2).

    Unwraps `<w:sdt><w:sdtContent>`, `<w:customXml>`, `<w:ins>`, `<w:moveTo>`, and `<mc:AlternateContent>`
    (`mc:Choice` and `mc:Fallback`) containers while skipping non-block markers (`w:bookmarkStart`,
    `w:bookmarkEnd`, `w:permStart`, `w:permEnd`, `w:proofErr`, `w:sectPr`, etc.).
    """
    blocks: list[LET._Element] = []

    def _walk(container: LET._Element) -> None:
        for ch in container:
            tag = ch.tag
            if tag in (f"{{{_NS_W}}}p", f"{{{_NS_W}}}tbl"):
                blocks.append(ch)
            elif tag == f"{{{_NS_W}}}sdt":
                sdt_c = ch.find(f"{{{_NS_W}}}sdtContent")
                if sdt_c is not None:
                    _walk(sdt_c)
            elif tag in (
                f"{{{_NS_W}}}customXml",
                f"{{{_NS_W}}}ins",
                f"{{{_NS_W}}}del",
                f"{{{_NS_W}}}moveTo",
                f"{{{_NS_W}}}moveFrom",
                f"{{{_NS_W}}}smartTag",
            ):
                _walk(ch)
            elif tag == f"{{{_NS_MC}}}AlternateContent":
                for branch in ch:
                    if branch.tag in (f"{{{_NS_MC}}}Choice", f"{{{_NS_MC}}}Fallback"):
                        _walk(branch)

    _walk(body)
    return blocks


def _word_element_plain_text(el: LET._Element, *, include_deleted: bool = False) -> str:
    parts: list[str] = []
    for node in el.iter():
        if node.text and (
            node.tag == f"{{{_NS_W}}}t" or (include_deleted and node.tag == f"{{{_NS_W}}}delText")
        ):
            parts.append(node.text)
    return re.sub(r"\s+", " ", "".join(parts)).strip()


def _verify_docx_block_match(target_el: LET._Element, expected_blk: dict[str, Any] | None) -> None:
    """Belt-and-suspenders guard (N2, Issue 4): require EXACT normalized text equality (never substring!)
    between the resolved XML element and `extend_pages`'s reported block before mutating or deleting."""
    if not expected_blk:
        return
    exp_type = str(expected_blk.get("type") or "")
    if target_el.tag == f"{{{_NS_W}}}tbl":
        if exp_type and exp_type != "table":
            raise ValueError("target block_id content verification mismatch")
        return
    if exp_type == "table":
        raise ValueError("target block_id content verification mismatch")
    exp_norm = re.sub(r"\s+", " ", str(expected_blk.get("content") or "")).strip()
    if not exp_norm:
        return
    cur_text = _word_element_plain_text(target_el, include_deleted=False)
    all_text = _word_element_plain_text(target_el, include_deleted=True)
    if cur_text != exp_norm and all_text != exp_norm:
        raise ValueError("target block_id content verification mismatch")


def _summarize_word_bundle(
    bundle: dict[str, Any], *, max_blocks: int = 200
) -> tuple[list[dict[str, Any]], bool]:
    raw_blocks = bundle.get("blocks") or []
    truncated = len(raw_blocks) > max_blocks
    out: list[dict[str, Any]] = []
    used_chars = 0
    for blk in raw_blocks[:max_blocks]:
        bid = str(blk.get("id") or "")
        content_s = str(blk.get("content", ""))
        if len(content_s) > 1_000:
            content_s = content_s[:1_000]
            truncated = True
        item: dict[str, Any] = {
            "id": bid,
            "type": blk.get("type"),
            "body_index": _body_index_from_block_id(bid),
            "content": content_s,
        }
        details = blk.get("details") or {}
        if details.get("headingLevel") is not None:
            item["heading_level"] = details["headingLevel"]
        if details.get("styleId"):
            item["style_id"] = details["styleId"]
        item_sz = len(json.dumps(item, default=str))
        if used_chars + item_sz > MAX_INSPECT_JSON_BYTES and out:
            truncated = True
            break
        out.append(item)
        used_chars += item_sz
    return out, truncated


def _trim_word_metadata_list(
    items: list[Any], *, limit: int, char_budget: int
) -> tuple[list[dict[str, Any]], bool]:
    out: list[dict[str, Any]] = []
    truncated = len(items) > limit
    used = 0
    for raw in items[:limit]:
        if isinstance(raw, dict):
            compact = {
                k: (str(v)[:500] if isinstance(v, str) else v)
                for k, v in raw.items()
                if k in ("id", "author", "date", "type", "text", "content", "resolved")
            }
        else:
            compact = {"text": str(raw)[:500]}
        sz = len(json.dumps(compact, default=str))
        if used + sz > char_budget:
            truncated = True
            break
        out.append(compact)
        used += sz
    return out, truncated


def _enforce_inspect_total_budget(
    out: dict[str, Any],
    *,
    list_key: str,
    max_bytes: int = MAX_INSPECT_JSON_BYTES,
) -> dict[str, Any]:
    """Guarantee total serialized JSON size of an inspect response never exceeds `max_bytes` (M7, Issue 5)."""
    raw_len = len(json.dumps(out, default=str))
    if raw_len <= max_bytes:
        return out
    out["truncated"] = True
    if "exported_html" in out and isinstance(out["exported_html"], str):
        excess = raw_len - max_bytes + 128
        keep = max(0, len(out["exported_html"]) - excess)
        out["exported_html"] = out["exported_html"][:keep]
        raw_len = len(json.dumps(out, default=str))
        if raw_len <= max_bytes:
            return out
    fcp = out.get("file_custom_properties")
    if isinstance(fcp, dict) and len(json.dumps(fcp, default=str)) > 4_000:
        trimmed_fcp: dict[str, str] = {}
        for k, v in fcp.items():
            if len(trimmed_fcp) >= 20:
                break
            trimmed_fcp[str(k)[:80]] = str(v)[:120]
        out["file_custom_properties"] = trimmed_fcp
        if len(json.dumps(out, default=str)) <= max_bytes:
            return out
    items = out.get(list_key)
    min_keep = 1 if (isinstance(items, list) and len(items) > 0) else 0
    if isinstance(items, list):
        while len(items) > min_keep and len(json.dumps(out, default=str)) > max_bytes:
            items.pop()
        if len(items) == 1 and isinstance(items[0], dict):
            for sub_key in ("rows", "blocks"):
                sub = items[0].get(sub_key)
                if isinstance(sub, list):
                    while len(sub) > 1 and len(json.dumps(out, default=str)) > max_bytes:
                        sub.pop()
    if len(json.dumps(out, default=str)) <= max_bytes:
        return out
    tinfo = out.get("template_info")
    if isinstance(tinfo, dict):
        tinfo = dict(tinfo)
        tinfo.pop("sample_slides", None)
        out["template_info"] = tinfo
        if len(json.dumps(out, default=str)) <= max_bytes:
            return out
        if isinstance(tinfo.get("layouts"), list):
            lays = list(tinfo["layouts"])
            tinfo["layouts"] = lays
            while len(lays) > 8 and len(json.dumps(out, default=str)) > max_bytes:
                lays.pop()
        if len(json.dumps(out, default=str)) > max_bytes:
            out["template_info"] = {
                "slide_size": tinfo.get("slide_size"),
                "is_template": tinfo.get("is_template"),
                "styling_mode": tinfo.get("styling_mode"),
                "layout_count": tinfo.get("layout_count"),
                "theme": tinfo.get("theme"),
            }
    return out


def inspect_docx(
    data: bytes,
    *,
    include_revisions: bool = True,
    include_words: bool = False,
    include_charts: bool = True,
    export_html: bool = False,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    max_blocks: int = 200,
) -> dict[str, Any]:
    """Inspect a Word (`.docx`/`.doc`/`.odt`) document using Extend-HQ `extend_pages` with strict total budget (M7)."""
    validate_office_input_bounds(data)
    bundle = extend_pages.parse_bundle(
        data,
        {
            "includeRevisions": include_revisions,
            "includeWords": include_words,
            "includeCharts": include_charts,
        },
    )
    blocks_out, truncated = _summarize_word_bundle(bundle, max_blocks=max_blocks)
    comments, c_trunc = _trim_word_metadata_list(
        bundle.get("comments") or [], limit=MAX_INSPECT_COMMENTS, char_budget=4_000
    )
    revisions, r_trunc = _trim_word_metadata_list(
        bundle.get("revisions") or [], limit=MAX_INSPECT_REVISIONS, char_budget=4_000
    )
    truncated = truncated or c_trunc or r_trunc
    out: dict[str, Any] = {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "parser_version": bundle.get("parserVersion"),
        "document_id": bundle.get("documentId"),
        "block_count": len(bundle.get("blocks") or []),
        "blocks": blocks_out,
        "comments": comments,
        "revisions": revisions,
        "warnings": (bundle.get("warnings") or [])[:50],
        "file_custom_properties": _extract_file_custom_properties(data, max_items=40),
        "truncated": truncated,
    }
    if export_html:
        exported = extend_pages.export(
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
    return _enforce_inspect_total_budget(out, list_key="blocks")


def export_docx_html(
    data: bytes,
    *,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    include_revisions: bool = False,
) -> dict[str, Any]:
    """Extract clean bounded HTML/Markdown/CSV from Word via Extend-HQ `extend_pages`."""
    validate_office_input_bounds(data)
    bundle = extend_pages.parse_bundle(data, {"includeRevisions": include_revisions})
    req: dict[str, Any] = {
        "blocks": bundle.get("blocks") or [],
        "assets": bundle.get("assets") or {},
        "tableFormat": table_format,
    }
    if include_revisions and bundle.get("revisionInlines"):
        req["revisionInlines"] = bundle["revisionInlines"]
    exported = extend_pages.export(req)
    content = str(exported.get("content", ""))
    truncated = len(content) > MAX_EXPORT_CHARS
    return {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "document_id": bundle.get("documentId"),
        "content": content[:MAX_EXPORT_CHARS],
        "total_chars": len(content),
        "truncated": truncated,
        "block_count": len(bundle.get("blocks") or []),
    }
