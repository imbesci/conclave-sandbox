from __future__ import annotations

from sandbox_mcp.pptx_qa.deck_file import DeckFile, DeckSlide
from sandbox_mcp.pptx_render.colors import _resolve_bg_color
from sandbox_mcp.pptx_render.painter import SlideLook, _is_serif


def _look_of_slide(deck: DeckFile, slide: DeckSlide) -> SlideLook:
    clr_scheme, clr_map = slide.clr_scheme, slide.clr_map
    background = (
        _resolve_bg_color(slide.root, clr_scheme, clr_map)
        or _resolve_bg_color(slide.layout_root, clr_scheme, clr_map)
        or _resolve_bg_color(slide.master_root, clr_scheme, clr_map)
        or (slide.layout.bg_hex if slide.layout else None)
        or deck.catalog.master_bg_hex
        or clr_scheme.get(clr_map.get("bg1", "lt1"))
        or "FFFFFF"
    )
    return SlideLook(
        clr_scheme=clr_scheme,
        clr_map=clr_map,
        background=background,
        text_color=clr_scheme.get(clr_map.get("tx1", "dk1")) or "1E293B",
        serif=_is_serif((slide.layout or deck.catalog).major_font),
        placeholder_bounds=slide.placeholder_bounds(),
        layout_root=slide.layout_root,
        master_root=slide.master_root,
    )
