from __future__ import annotations

from collections.abc import Callable
from typing import Any

from sandbox_mcp.pptx_builder.assets import PackIconContext
from sandbox_mcp.pptx_builder.shapes import _rect_shape
from sandbox_mcp.pptx_builder.slide_pen import SlidePen
from sandbox_mcp.pptx_icons.names import resolve_icon_name
from sandbox_mcp.pptx_icons.rendering import render_icon_shapes
from sandbox_mcp.pptx_templates.icon_cloning import clone_harvested_icon_xml
from sandbox_mcp.pptx_templates.icon_search import match_harvested_icon

_PACK_PREFIXES = ("pack:", "corp:", "brand:", "template:")


def _icon_shapes(
    pen: SlidePen,
    name: str,
    asked: Any,
    x: int,
    y: int,
    size: int,
    *,
    color: str,
    badge: bool = False,
    fallback: str | None = None,
) -> list[str]:
    """Render an icon preferring the active corporate slide pack's harvested accessible icons first,
    then gracefully falling back to the built-in offline DrawingML vector icon library (emitting a warning
    when an explicit `pack:`/`corp:`/`brand:`/`template:` icon misses, M6)."""
    icon = str(asked).strip() if isinstance(asked, str) else ""
    pack = pen.assets.pack_icons
    if icon and pack is not None:
        shapes = _pack_icon_shapes(pen, pack, name, icon, x, y, size, badge=badge)
        if shapes:
            return shapes
    built_in = (resolve_icon_name(icon) if icon else None) or fallback
    if icon.lower().startswith(_PACK_PREFIXES):
        _warn_about_missing_icon(pen, icon, built_in)
    if not built_in:
        return []
    return render_icon_shapes(
        pen.seq,
        built_in,
        x,
        y,
        size,
        color=color,
        badge_fill=pen.theme.accent_soft if badge else None,
        name_prefix=name,
    )


def _pack_icon_shapes(
    pen: SlidePen, pack: PackIconContext, name: str, icon: str, x: int, y: int, size: int, *, badge: bool
) -> list[str]:
    found = match_harvested_icon(pack.icons, icon) if pack.icons else None
    if found is None:
        return []
    pad = int(size * 0.14) if badge else 0
    cloned = clone_harvested_icon_xml(
        pack.src_parts,
        found,
        x_emu=x + pad,
        y_emu=y + pad,
        w_emu=max(10_000, size - 2 * pad),
        h_emu=max(10_000, size - 2 * pad),
        next_shape_id_fn=pen.seq.next,
        next_rel_id_fn=_rel_id_maker(pen.rels),
        media_out=pen.assets.media_out,
        media_counter=pen.assets.media_counter,
        media_cache=pack.media_cache,
    )
    if cloned is None:
        return []
    icon_xml, added_rels = cloned
    pen.rels.extend(added_rels)
    if found.icon_id not in pack.used_icons:
        pack.used_icons.append(found.icon_id)
    if not badge:
        return [icon_xml]
    background = _rect_shape(
        pen.seq, f"{name}_Bg", x, y, size, size, fill=pen.theme.accent_soft, rounded=True, radius_adj=22000
    )
    return [background, icon_xml]


def _rel_id_maker(rels: list[tuple[str, str]]) -> Callable[[], str]:
    used = {rel_id for rel_id, _ in rels}
    number = 10 + len(rels)

    def next_rel_id() -> str:
        nonlocal number
        while f"rId{number}" in used:
            number += 1
        rel_id = f"rId{number}"
        used.add(rel_id)
        number += 1
        return rel_id

    return next_rel_id


def _warn_about_missing_icon(pen: SlidePen, icon: str, built_in: str | None) -> None:
    warning = f"slide pack icon {icon!r} was not found in the active slide pack; " + (
        f"fell back to built-in icon {built_in!r}" if built_in else "omitted"
    )
    pack = pen.assets.pack_icons
    for warnings in (pen.assets.warnings, pack.warnings if pack else None):
        if warnings is not None and warning not in warnings:
            warnings.append(warning)
