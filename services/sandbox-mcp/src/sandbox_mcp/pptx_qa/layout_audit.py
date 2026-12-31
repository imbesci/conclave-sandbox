from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_qa.basics import _MAX_AUDITED_SLIDES, _MAX_SHAPES_PER_SLIDE, _local_name
from sandbox_mcp.pptx_qa.deck_file import DeckFile
from sandbox_mcp.pptx_qa.master_shapes import _note_master_shapes
from sandbox_mcp.pptx_qa.overlap_checks import _check_overlaps
from sandbox_mcp.pptx_qa.shape_checks import _check_shape
from sandbox_mcp.pptx_qa.slide_record import LayoutIssues, SlideRecord, _start_record
from sandbox_mcp.pptx_qa.table_checks import _check_table
from sandbox_mcp.pptx_templates.shape_reading import _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_P


def audit_pptx_layout(
    parts: dict[str, bytes],
    *,
    slide_indices: list[int] | set[int] | None = None,
) -> dict[str, Any]:
    """Run deterministic geometric & visual quality checks across slides in an OOXML `.pptx` package.

    When `slide_indices` is provided (e.g. from `mutate_pptx`), audits only those 0-based slide
    indices so untouched pre-existing slides are not reported as mutation defects (H3e).
    """
    deck = DeckFile(parts)
    total = len(deck.slides)
    if slide_indices is not None:
        audited = sorted({int(i) for i in slide_indices if 0 <= int(i) < total})[:_MAX_AUDITED_SLIDES]
    else:
        audited = list(range(min(total, _MAX_AUDITED_SLIDES)))
    issues = LayoutIssues()
    for index in audited:
        slide = deck.slide(index)
        if slide is not None:
            _audit_slide(_start_record(deck, index, slide, issues))
    report = _score_layout(total, issues.found)
    if slide_indices is not None:
        report["audited_slides"] = audited
    return report


def _audit_slide(record: SlideRecord) -> None:
    shapes = record.slide.root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if shapes is None:
        return
    _note_master_shapes(record)
    for node in list(shapes)[:_MAX_SHAPES_PER_SLIDE]:
        kind = _local_name(node.tag)
        if kind == "pic":
            rect = _extract_xfrm_bounds(node)
            if rect[2] > 0 and rect[3] > 0:
                record.pictures.append(rect)
                record.covering_areas.append(rect)
        elif kind == "sp":
            _check_shape(record, node)
        elif kind == "graphicFrame":
            _check_table(record, node)
    _check_overlaps(record)


def _score_layout(slide_count: int, issues: list[dict[str, Any]]) -> dict[str, Any]:
    severities = [issue["severity"] for issue in issues]
    high, medium, low = (severities.count(name) for name in ("high", "medium", "low"))
    score = max(0, 100 - high * 12 - medium * 4 - low)
    rank = {"high": 0, "medium": 1, "low": 2}
    issues.sort(key=lambda issue: (rank.get(issue["severity"], 9), issue["slide_index"], issue["code"]))
    return {
        "score": score,
        "passed": high == 0 and score >= 80,
        "slide_count": slide_count,
        "issue_count": len(issues),
        "high_count": high,
        "medium_count": medium,
        "issues": issues[:25],
    }
