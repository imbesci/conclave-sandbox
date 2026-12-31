from __future__ import annotations

import posixpath
from typing import Any

from sandbox_mcp.office.pptx.assets import _make_slide_image_asset
from sandbox_mcp.office.pptx.deck_edit import DeckEdit
from sandbox_mcp.office.pptx.deck_plan import last_media_number
from sandbox_mcp.office.pptx.media import _REL_IMAGE, _ensure_pptx_media_content_types
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.slide_parts import _pick_layout_for_section
from sandbox_mcp.office.pptx.text_edits import _extract_op_image_bytes
from sandbox_mcp.office.xlsx.cell_operations import _OpSpec
from sandbox_mcp.office.xml_names import _NS_REL, _REL_SLIDE_LAYOUT
from sandbox_mcp.pptx_builder.assets import SlideImageAsset
from sandbox_mcp.pptx_builder.content_slide import build_modern_content_slide
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide
from sandbox_mcp.pptx_builder.sections import _normalize_section
from sandbox_mcp.pptx_builder.template_content import build_template_content_slide
from sandbox_mcp.pptx_builder.template_cover import build_template_divider_slide
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.layouts import LayoutSpec
from sandbox_mcp.pptx_templates.package_paths import _resolve_target
from sandbox_mcp.pptx_templates.slide_cloning import register_new_slide

_SlideXml = tuple[str, list[tuple[str, str]]]


def add_slide(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    """Add a slide in the look of the deck: with one of its layouts where it has some, drawn otherwise."""
    image = _make_slide_image_asset(
        _extract_op_image_bytes(op, "add_slide"),
        op.get("image") if isinstance(op.get("image"), dict) else None,
    )
    section = _normalize_section(dict(op))
    layout = _choose_layout(deck, op, section, has_image=image is not None)
    theme = resolve_theme(
        op.get("theme"),
        brand=op.get("brand") if isinstance(op.get("brand"), dict) else None,
        template_catalog=deck.catalog,
        saved_theme=deck.saved_theme,
    )
    if section["layout_low"] == "section":
        slide_xml, image_rels = _build_divider(deck, op, section, layout, theme)
    else:
        slide_xml, image_rels = _build_content(deck, op, layout, theme, image)
    _ensure_pptx_media_content_types(deck.parts)

    insert_at = op.get("insert_at")
    new_part, _ = register_new_slide(
        deck.parts,
        slide_xml.encode(),
        layout_part=layout.part if layout is not None else _layout_of_first_slide(deck),
        extra_rels=[(rid, _REL_IMAGE, target) for rid, target in image_rels],
        insert_at=int(insert_at) if insert_at is not None else None,
    )
    if op.get("notes"):
        _write_notes_slide(deck.parts, new_part, str(op["notes"]))
    deck.touched_slides.add(new_part)
    return {"slide_part": new_part, **({"layout": layout.name} if layout is not None else {})}


def _choose_layout(
    deck: DeckEdit, op: _OpSpec, section: dict[str, Any], *, has_image: bool
) -> LayoutSpec | None:
    is_divider = section["layout_low"] == "section"
    asked_for_one = any(op.get(name) is not None for name in ("layout", "layout_name", "layout_index"))
    has_real_layouts = deck.catalog.styling_mode == "theme_master" and any(
        layout.placeholders for layout in deck.catalog.layouts
    )
    if not has_real_layouts and (is_divider or not asked_for_one):
        return None
    if is_divider:
        return deck.catalog.pick_layout(
            name_or_role=section["layout"], prefer_roles=("section", "cover", "title_only", "blank")
        )
    return _pick_layout_for_section(deck.catalog, section, has_image=has_image, warnings=deck.warnings)


def _build_divider(
    deck: DeckEdit, op: _OpSpec, section: dict[str, Any], layout: LayoutSpec | None, theme: DeckTheme
) -> _SlideXml:
    content = {
        "section_num": int(op.get("section_num", 1)),
        "heading": section["heading"],
        "subtitle": section["subtitle"] or section["text"],
        "watermark": deck.watermark,
        "theme": theme,
    }
    if layout is not None:
        return build_template_divider_slide(layout=layout, **content)
    return build_section_divider_slide(**content)


def _build_content(
    deck: DeckEdit,
    op: _OpSpec,
    layout: LayoutSpec | None,
    theme: DeckTheme,
    image: SlideImageAsset | None,
) -> _SlideXml:
    heading = str(op.get("heading") or op.get("title") or "New Slide")
    section = dict(op)
    if not section.get("heading") and not section.get("title"):
        section["heading"] = heading
    media: list[tuple[str, bytes]] = []
    content = {
        "section": section,
        "deck_title": deck.title or heading,
        "slide_num": len(deck.slides) + 1,
        "total_slides": len(deck.slides) + 1,
        "watermark": deck.watermark,
        "theme": theme,
        "media_out": media,
        "media_counter": [last_media_number(deck.parts)],
        "slide_image": image,
        "pack_icon_ctx": deck.pack_icons,
        "warnings": deck.warnings,
    }
    if layout is not None:
        slide = build_template_content_slide(layout=layout, styling_mode=deck.catalog.styling_mode, **content)
    else:
        slide = build_modern_content_slide(**content)
    deck.parts.update(media)
    return slide


def _layout_of_first_slide(deck: DeckEdit) -> str:
    if deck.slides:
        first_slide = deck.slides[0][2]
        rels_path = f"ppt/slides/_rels/{posixpath.basename(first_slide)}.rels"
        if rels_path in deck.parts:
            for rel in deck.read(rels_path).findall(f"{{{_NS_REL}}}Relationship"):
                if rel.get("Type") == _REL_SLIDE_LAYOUT and rel.get("Target"):
                    layout_part = _resolve_target(first_slide, rel.get("Target", ""))
                    if layout_part and layout_part in deck.parts:
                        return layout_part
                    break
    return "ppt/slideLayouts/slideLayout1.xml"
