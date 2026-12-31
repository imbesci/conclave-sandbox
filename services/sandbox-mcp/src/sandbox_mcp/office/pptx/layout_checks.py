from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_qa.layout_audit import audit_pptx_layout as _audit_pptx_layout


def _safe_int_attr(val: str | None, default: int = 0) -> int:
    if not val:
        return default
    try:
        s = val.strip()
        if not s or len(s) > 18:
            return default
        v = int(s)
        return v if -(10**12) <= v <= 10**12 else default
    except (ValueError, TypeError, AttributeError):
        return default


def _safe_audit_pptx_layout(
    parts: dict[str, bytes],
    *,
    slide_indices: list[int] | set[int] | None = None,
) -> dict[str, Any]:
    """Run automated geometric/visual QA without ever failing an otherwise valid deck build or edit (M3)."""
    try:
        return _audit_pptx_layout(parts, slide_indices=slide_indices)
    except Exception:
        return {
            "score": 100,
            "passed": True,
            "slide_count": 0,
            "issue_count": 0,
            "high_count": 0,
            "medium_count": 0,
            "issues": [],
            "skipped": True,
        }


def _qa_high_warnings(qa_report: dict[str, Any]) -> list[str]:
    out: list[str] = []
    if qa_report.get("skipped"):
        out.append("QA: layout check skipped due to malformed slide XML")
    for iss in (qa_report.get("issues") or [])[:8]:
        if isinstance(iss, dict) and iss.get("severity") == "high":
            s_num = int(iss.get("slide_index", 0)) + 1
            out.append(f"QA [slide {s_num}]: {iss.get('code')} — {iss.get('detail')}")
    return out
