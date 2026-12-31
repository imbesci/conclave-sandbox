from __future__ import annotations

from typing import Any

from sandbox_mcp.office.pptx.built_in_decks import create_built_in_deck
from sandbox_mcp.office.pptx.deck_plan import DeckPlan
from sandbox_mcp.office.pptx.template_decks import create_deck_from_template
from sandbox_mcp.office.provenance import DeliverableProvenance

_NOTHING_GIVEN = {
    "heading": "Executive Summary",
    "bullets": ["Prepared inside Conclave compliance envelope."],
}


def create_pptx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "ic_memo_pptx",
    theme: str | dict[str, Any] | None = None,
    brand: dict[str, Any] | None = None,
    template_bytes: bytes | None = None,
    logo_bytes: bytes | None = None,
    logo_dark_bytes: bytes | None = None,
    slide_images: dict[int, bytes] | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    include_provenance_slide: bool = False,
    kicker: str | None = None,
    skip_cover: bool = False,
) -> tuple[bytes, dict[str, Any]]:
    """Create a corporate or executive OOXML `.pptx` deck supporting corporate `.pptx`/`.potx` template
    inheritance, custom Brand Kits, vector icons, logos, images, charts, tables, and Extend-HQ verification."""
    if sections is None:
        sections = [] if tables else [dict(_NOTHING_GIVEN)]
    plan = DeckPlan(
        title=title,
        subtitle=subtitle,
        template=template,
        provenance=provenance,
        theme=theme,
        brand=brand,
        raw_sections=list(sections),
        tables=list(tables or []),
        images=slide_images or {},
        custom_fonts=custom_fonts,
        include_provenance_slide=include_provenance_slide,
        kicker=kicker or "",
        skip_cover=skip_cover,
    )
    if template_bytes is not None:
        return create_deck_from_template(
            plan, template_bytes, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes
        )
    return create_built_in_deck(plan, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes)
