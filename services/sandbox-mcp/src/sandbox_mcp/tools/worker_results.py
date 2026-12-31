from __future__ import annotations

import json
import math
from typing import Any

from sandbox_mcp.export_checks.zip_scan import _scan_zip_xml
from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
from sandbox_mcp.office.limits import MAX_INSPECT_JSON_BYTES
from sandbox_mcp.office.provenance import DeliverableProvenance

_ALLOWED_WORKER_META_KEYS = frozenset(
    {
        "family",
        "processor",
        "sheet_names",
        "calculation",
        "operations_applied",
        "neutralized_formulas",
        "block_count",
        "comment_count",
        "revision_count",
        "slide_count",
        "parser_version",
        "document_id",
        "theme_applied",
        "template_used",
        "layouts_used",
        "pack_icons_used",
        "qa",
        "warnings",
    }
)


def _sanitize_qa_report(raw: Any) -> dict[str, Any] | None:
    """Strictly whitelist & clamp geometric/visual QA output returned from the isolated worker."""
    if not isinstance(raw, dict):
        return None

    def _clamp_int(val: Any, lo: int, hi: int, default: int) -> int:
        if isinstance(val, bool) or not isinstance(val, (int, float)):
            return default
        if isinstance(val, float) and not math.isfinite(val):
            return default
        return max(lo, min(hi, int(val)))

    issues_out: list[dict[str, Any]] = []
    for iss in (raw.get("issues") or [])[:25]:
        if not isinstance(iss, dict):
            continue
        sev = str(iss.get("severity") or "medium").lower()
        if sev not in ("high", "medium", "low"):
            sev = "medium"
        issues_out.append(
            {
                "slide_index": _clamp_int(iss.get("slide_index"), 0, 10_000, 0),
                "severity": sev,
                "code": str(iss.get("code") or "layout")[:40],
                "shape": str(iss.get("shape") or "")[:64],
                "detail": str(iss.get("detail") or "")[:220],
            }
        )
    out_qa: dict[str, Any] = {
        "score": _clamp_int(raw.get("score"), 0, 100, 100),
        "passed": bool(raw.get("passed", True)),
        "slide_count": _clamp_int(raw.get("slide_count"), 0, 10_000, 0),
        "issue_count": _clamp_int(raw.get("issue_count"), 0, 10_000, len(issues_out)),
        "high_count": _clamp_int(raw.get("high_count"), 0, 10_000, 0),
        "medium_count": _clamp_int(raw.get("medium_count"), 0, 10_000, 0),
        "issues": issues_out,
    }
    if isinstance(raw.get("audited_slides"), list):
        out_qa["audited_slides"] = [
            _clamp_int(i, 0, 10_000, 0)
            for i in raw["audited_slides"][:80]
            if isinstance(i, int) and not isinstance(i, bool) and i >= 0
        ]
    if raw.get("skipped") is True:
        out_qa["skipped"] = True
    return out_qa


def _whitelist_worker_meta(meta_info: Any) -> dict[str, Any]:
    """Whitelist & clamp safe worker metadata keys so an executor or template-controlled string can NEVER
    overwrite server-authoritative fields or bloat tool responses (N6, Issue 3)."""
    if not isinstance(meta_info, dict):
        return {}
    out: dict[str, Any] = {}
    for k, v in meta_info.items():
        if k not in _ALLOWED_WORKER_META_KEYS:
            continue
        if k in ("family", "processor", "parser_version", "document_id"):
            out[k] = str(v)[:120] if v is not None else None
        elif k == "theme_applied":
            out[k] = str(v)[:64] if v is not None else None
        elif k == "template_used":
            out[k] = bool(v)
        elif k == "layouts_used":
            out[k] = [str(x)[:80] for x in v[:40]] if isinstance(v, list) else []
        elif k == "pack_icons_used":
            out[k] = [str(x)[:64] for x in v[:40]] if isinstance(v, list) else []
        elif k == "qa":
            qa_clean = _sanitize_qa_report(v)
            if qa_clean is not None:
                out[k] = qa_clean
        elif k == "warnings":
            out[k] = [str(x)[:300] for x in v[:50]] if isinstance(v, list) else []
        elif k == "sheet_names":
            out[k] = [str(x)[:64] for x in v[:100]] if isinstance(v, list) else []
        elif k in ("block_count", "comment_count", "revision_count", "slide_count"):
            out[k] = int(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
        else:
            out[k] = v
    return out


_ALLOWED_INSPECT_KEYS = frozenset(
    {
        "family",
        "format",
        "processor",
        "parser_version",
        "document_id",
        "source",
        "block_count",
        "blocks",
        "comments",
        "revisions",
        "slide_count",
        "slides",
        "template_info",
        "sheet_names",
        "named_ranges",
        "calculation",
        "formula_errors",
        "sheets",
        "warnings",
        "file_custom_properties",
        "exported_html",
        "content",
        "total_chars",
        "truncated",
    }
)


def _cap_server_inspect_payload(obj: Any) -> dict[str, Any]:
    """Server-side strict whitelist & hard total-size enforcement on untrusted executor inspect/export payloads
    (M7, Issue 5): guarantees output ALWAYS fits within `MAX_INSPECT_JSON_BYTES` even against a hostile worker."""
    if not isinstance(obj, dict):
        return {"truncated": True}
    clipped = {k: v for k, v in obj.items() if k in _ALLOWED_INSPECT_KEYS}
    if len(json.dumps(clipped, default=str)) <= MAX_INSPECT_JSON_BYTES:
        return clipped
    clipped["truncated"] = True
    if isinstance(clipped.get("exported_html"), str):
        clipped["exported_html"] = ""
    if isinstance(clipped.get("content"), str):
        clipped["content"] = clipped["content"][: max(0, MAX_INSPECT_JSON_BYTES - 1024)]
    if (
        isinstance(clipped.get("file_custom_properties"), dict)
        and len(json.dumps(clipped["file_custom_properties"], default=str)) > 4_000
    ):
        clipped["file_custom_properties"] = {}
    for key in ("slides", "blocks", "sheets", "comments", "revisions", "warnings"):
        lst = clipped.get(key)
        if isinstance(lst, list):
            lst = list(lst)
            clipped[key] = lst
            min_len = 1 if len(lst) > 0 else 0
            while len(lst) > min_len and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
                lst.pop()
    if (
        isinstance(clipped.get("template_info"), dict)
        and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES
    ):
        ti = dict(clipped["template_info"])
        ti.pop("sample_slides", None)
        clipped["template_info"] = ti
        if (
            isinstance(ti.get("layouts"), list)
            and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES
        ):
            lays = list(ti["layouts"])
            ti["layouts"] = lays
            while len(lays) > 8 and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
                lays.pop()
        if len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
            clipped["template_info"] = {
                "slide_size": ti.get("slide_size"),
                "is_template": ti.get("is_template"),
                "styling_mode": ti.get("styling_mode"),
                "layout_count": ti.get("layout_count"),
                "theme": ti.get("theme"),
            }
        if len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
            clipped.pop("template_info", None)
    if len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
        fam = clipped.get("family")
        proc = clipped.get("processor")
        return {
            "family": fam[:64] if isinstance(fam, str) else None,
            "processor": proc[:64] if isinstance(proc, str) else None,
            "truncated": True,
        }
    return clipped


def _verify_and_scan_office_output(
    data: bytes,
    *,
    original_bytes: bytes | None = None,
    fmt: str | None = None,
    expected_provenance: DeliverableProvenance | None = None,
    extra_regex: str = "",
) -> str | None:
    """Verify OOXML output invariants AND run full ZIP/XML/comment/extra DLP scanning with ONE ZipFile open."""
    verified = verify_office_output_invariants(
        data,
        original_bytes=original_bytes,
        fmt=fmt,
        expected_provenance=expected_provenance,
        return_parts=True,
    )
    assert verified is not None
    parts, infos, archive_comment = verified
    return _scan_zip_xml(
        data,
        extra_regex=extra_regex,
        preloaded_parts=parts,
        preloaded_infos=infos,
        preloaded_comment=archive_comment,
    )
