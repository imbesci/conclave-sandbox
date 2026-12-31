from __future__ import annotations

from sandbox_mcp.pptx_qa.basics import _MAX_PAIRWISE_BOXES
from sandbox_mcp.pptx_qa.geometry import _rect_intersection_area
from sandbox_mcp.pptx_qa.slide_record import AuditedText, SlideRecord


def _check_overlaps(record: SlideRecord) -> None:
    visible = [text for text in record.texts if not _is_covered(record, text)][:_MAX_PAIRWISE_BOXES]
    for i, first in enumerate(visible):
        for second in visible[i + 1 :]:
            overlap = _text_overlap(first, second)
            if overlap >= 0.14:
                record.add_issue(
                    "high",
                    "text_overlap",
                    f"{first.name} / {second.name}",
                    f"'{first.text[:28]}' overlaps '{second.text[:28]}' ({overlap * 100:.0f}% overlap)",
                )
        for table_name, table_rect in record.tables:
            shared = _rect_intersection_area(first.needed_rect, table_rect)
            if shared > 0 and shared / _area(first.needed_rect) >= 0.12:
                record.add_issue(
                    "high",
                    "text_overlap",
                    f"{first.name} / {table_name}",
                    f"Text '{first.text[:32]}' overlaps table '{table_name}'",
                )


def _area(rect: tuple[int, int, int, int]) -> int:
    return max(1, rect[2] * rect[3])


def _is_covered(record: SlideRecord, text: AuditedText) -> bool:
    """Whether the slide hides this text of its master or layout."""
    return text.is_master and any(
        _rect_intersection_area(text.rect, area) / _area(text.rect) >= 0.55 for area in record.covering_areas
    )


def _text_overlap(first: AuditedText, second: AuditedText) -> float:
    """The share of the smaller text that is under the other one; none where that is meant to be."""
    if first.is_master and second.is_master:
        return 0.0
    shared = _rect_intersection_area(first.needed_rect, second.needed_rect)
    if shared <= 0:
        return 0.0
    overlap = shared / min(_area(first.needed_rect), _area(second.needed_rect))
    if first.is_master != second.is_master:
        a, b = first.compared_text, second.compared_text
        if a and b and (a == b or (overlap >= 0.45 and (a in b or b in a))):
            return 0.0
    return overlap
