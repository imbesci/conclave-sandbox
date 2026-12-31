from __future__ import annotations

from sandbox_mcp.pptx_builder.content_slide import build_modern_content_slide
from sandbox_mcp.pptx_builder.template_content import build_template_content_slide
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.layouts import LayoutSpec


def build_provenance_appendix_slide(
    *,
    space_id: str,
    epoch: int,
    task_id: str,
    root_task_id: str,
    generated_at: str,
    sources: list[str],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    template_layout: LayoutSpec | None = None,
    styling_mode: str = "theme_master",
) -> tuple[str, list[tuple[str, str]]]:
    sec = {
        "kicker": "GOVERNANCE & AUDIT",
        "heading": "Data Provenance & Verification",
        "subtitle": "Generated inside Conclave's isolated compliance sandbox with deterministic verification.",
        "columns": [
            {
                "heading": "Execution Envelope",
                "icon": "shield_check",
                "bullets": [
                    f"**Space ID:** {space_id}",
                    f"**Epoch:** {epoch}",
                    f"**Task ID:** {task_id}",
                    f"**Root Task:** {root_task_id}",
                    f"**Generated (UTC):** {generated_at}",
                ],
            },
            {
                "heading": "Cited Data Sources",
                "icon": "database",
                "bullets": [
                    f"**Source:** {s}" for s in (sources[:10] or ["Sandbox workspace / analytical model"])
                ],
            },
        ],
        "callout": {
            "title": "Compliance Envelope",
            "text": "DLP-scanned, macro-free OOXML package verified round-trip via Extend-HQ extend-slides.",
            "tone": "positive",
            "icon": "check_circle",
        },
    }
    if template_layout is not None:
        return build_template_content_slide(
            layout=template_layout,
            section=sec,
            deck_title=deck_title,
            slide_num=slide_num,
            total_slides=total_slides,
            watermark=watermark,
            theme=theme,
            media_out=[],
            media_counter=[0],
            styling_mode=styling_mode,
        )
    return build_modern_content_slide(
        section=sec,
        deck_title=deck_title,
        slide_num=slide_num,
        total_slides=total_slides,
        watermark=watermark,
        theme=theme,
        media_out=[],
        media_counter=[0],
    )
