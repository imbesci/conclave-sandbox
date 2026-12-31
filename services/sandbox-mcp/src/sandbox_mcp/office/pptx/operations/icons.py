from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.pptx.deck_edit import DeckEdit
from sandbox_mcp.office.pptx.deck_plan import last_media_number
from sandbox_mcp.office.pptx.media import _REL_IMAGE, _ensure_pptx_media_content_types
from sandbox_mcp.office.pptx.slide_parts import _insert_into_sp_tree, _safe_emu
from sandbox_mcp.office.xlsx.cell_operations import _OpSpec
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import _NS_A, _NS_OREL, _NS_P, _NS_REL
from sandbox_mcp.pptx_builder.shapes import _ShapeSeq
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme
from sandbox_mcp.pptx_icons.names import resolve_icon_name
from sandbox_mcp.pptx_icons.rendering import render_icon_shapes
from sandbox_mcp.pptx_templates.icon_cloning import clone_harvested_icon_xml
from sandbox_mcp.pptx_templates.icon_search import match_harvested_icon
from sandbox_mcp.pptx_templates.package_paths import _rel_path_for
from sandbox_mcp.pptx_templates.part_names import next_shape_id

_SMALLEST_ICON_EMU = 120_000
_LARGEST_ICON_EMU = 3_657_600


@dataclass(frozen=True)
class _Square:
    x: int
    y: int
    size: int


def add_icon(deck: DeckEdit, op: _OpSpec) -> dict[str, Any]:
    """Add an icon of the slide pack, or a built-in one when the pack has none that matches."""
    slide_index, part = deck.slide_at(op["slide_index"])
    asked = str(op.get("icon") or "").strip()
    pack_icon = match_harvested_icon(deck.pack_icons.icons, asked) if deck.pack_icons else None
    built_in = resolve_icon_name(asked)
    if pack_icon is None and not built_in:
        raise ValueError(f"unknown icon name: {asked!r}")
    root = deck.read(part)
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        raise ValueError("malformed slide XML: missing spTree")
    square = _icon_square(deck, op)
    shape_ids = _ShapeSeq(next_shape_id(root))
    if pack_icon is not None and _add_pack_icon(deck, part, sp_tree, pack_icon, square, shape_ids):
        deck.write_slide(part, root)
        return {"slide_index": slide_index, "icon": pack_icon.icon_id, "icon_source": "slide_pack"}
    if not built_in:
        raise ValueError(f"unknown icon name: {asked!r}")
    if asked.lower().startswith(("pack:", "corp:", "brand:", "template:")):
        warning = f"slide pack icon {asked!r} was not found in the active slide pack; fell back to built-in icon {built_in!r}"
        if warning not in deck.warnings:
            deck.warnings.append(warning)
    _add_built_in_icon(deck, op, sp_tree, built_in, square, shape_ids)
    deck.write_slide(part, root)
    return {"slide_index": slide_index, "icon": built_in}


def _icon_square(deck: DeckEdit, op: _OpSpec) -> _Square:
    slide_w, slide_h = deck.catalog.slide_w, deck.catalog.slide_h
    x = _safe_emu(op.get("x_in"), 0.7, min_emu=0, max_emu=max(0, slide_w - _SMALLEST_ICON_EMU), name="x_in")
    y = _safe_emu(op.get("y_in"), 1.5, min_emu=0, max_emu=max(0, slide_h - _SMALLEST_ICON_EMU), name="y_in")
    largest = min(
        _LARGEST_ICON_EMU, max(_SMALLEST_ICON_EMU, slide_w - x), max(_SMALLEST_ICON_EMU, slide_h - y)
    )
    size = _safe_emu(op.get("size_in"), 0.55, min_emu=_SMALLEST_ICON_EMU, max_emu=largest, name="size_in")
    return _Square(x, y, size)


def _add_pack_icon(
    deck: DeckEdit,
    part: str,
    sp_tree: LET._Element,
    pack_icon: Any,
    square: _Square,
    shape_ids: _ShapeSeq,
) -> bool:
    rels_path = _rel_path_for(part)
    rels_root = (
        deck.read(rels_path)
        if rels_path in deck.parts
        else LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
    )
    used_ids = {rel.get("Id", "") for rel in rels_root.findall(f"{{{_NS_REL}}}Relationship")}

    def next_rel_id() -> str:
        number = 1
        while f"rId{number}" in used_ids:
            number += 1
        used_ids.add(f"rId{number}")
        return f"rId{number}"

    media: list[tuple[str, bytes]] = []
    cloned = clone_harvested_icon_xml(
        deck.pack_icons.src_parts,
        pack_icon,
        x_emu=square.x,
        y_emu=square.y,
        w_emu=square.size,
        h_emu=square.size,
        next_shape_id_fn=shape_ids.next,
        next_rel_id_fn=next_rel_id,
        media_out=media,
        media_counter=[last_media_number(deck.parts)],
        media_cache=deck.pack_icons.media_cache,
    )
    if cloned is None:
        return False
    icon_xml, added_rels = cloned
    deck.parts.update(media)
    for rel_id, target in added_rels:
        LET.SubElement(
            rels_root,
            f"{{{_NS_REL}}}Relationship",
            {"Id": rel_id, "Type": _REL_IMAGE, "Target": target},
        )
    if added_rels:
        deck.parts[rels_path] = _to_xml_bytes(rels_root)
        _ensure_pptx_media_content_types(deck.parts)
    _insert_into_sp_tree(sp_tree, _parse_xml(icon_xml.encode()))
    if pack_icon.icon_id not in deck.pack_icons.used_icons:
        deck.pack_icons.used_icons.append(pack_icon.icon_id)
    return True


def _add_built_in_icon(
    deck: DeckEdit,
    op: _OpSpec,
    sp_tree: LET._Element,
    icon: str,
    square: _Square,
    shape_ids: _ShapeSeq,
) -> None:
    theme = resolve_theme(None, template_catalog=deck.catalog, saved_theme=deck.saved_theme)
    shapes = render_icon_shapes(
        shape_ids,
        icon,
        square.x,
        square.y,
        square.size,
        color=str(op.get("color") or ("scheme:accent1" if theme.use_scheme_clr else theme.accent)),
        badge_fill=str(op.get("badge_color") or theme.accent_soft) if op.get("badge", True) else None,
        badge_shape=str(op.get("badge_shape") or "roundRect"),
        name_prefix=str(op.get("name") or "Icon"),
    )
    for shape_xml in shapes:
        with_namespaces = shape_xml.replace(
            "<p:sp>", f'<p:sp xmlns:p="{_NS_P}" xmlns:a="{_NS_A}" xmlns:r="{_NS_OREL}">', 1
        )
        _insert_into_sp_tree(sp_tree, _parse_xml(with_namespaces.encode()))
