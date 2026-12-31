from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from sandbox_mcp.pptx_builder.shapes import _rect_shape, _ShapeSeq
from sandbox_mcp.pptx_icons.names import resolve_icon_name
from sandbox_mcp.pptx_icons.rendering import render_icon_shapes
from sandbox_mcp.pptx_templates.icon_cloning import clone_harvested_icon_xml
from sandbox_mcp.pptx_templates.icon_search import match_harvested_icon
from sandbox_mcp.pptx_templates.layouts import HarvestedIcon


@dataclass
class PackIconContext:
    """Carries a corporate slide pack's harvested accessible icons so any slide component can clone them natively."""

    src_parts: dict[str, bytes]
    icons: list[HarvestedIcon]
    media_cache: dict[str, str] = field(default_factory=dict)
    used_icons: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def _next_extra_rid(extra_rels: list[tuple[str, str]]) -> str:
    used = {r for r, _ in extra_rels}
    n = 10 + len(extra_rels)
    while f"rId{n}" in used:
        n += 1
    return f"rId{n}"


def _make_rid_alloc(extra_rels: list[tuple[str, str]]) -> Callable[[], str]:
    used = {r for r, _ in extra_rels}
    nxt = [10 + len(extra_rels)]

    def _alloc() -> str:
        while f"rId{nxt[0]}" in used:
            nxt[0] += 1
        rid = f"rId{nxt[0]}"
        used.add(rid)
        nxt[0] += 1
        return rid

    return _alloc


def _emit_icon_shapes(
    seq: _ShapeSeq,
    raw_icon: Any,
    x: int,
    y: int,
    size: int,
    *,
    color: str,
    badge_fill: str | None = None,
    name_prefix: str = "Icon",
    fallback_builtin: str | None = None,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    """Render an icon preferring the active corporate slide pack's harvested accessible icons first,
    then gracefully falling back to the built-in offline DrawingML vector icon library (emitting a warning
    when an explicit `pack:`/`corp:`/`brand:`/`template:` icon misses, M6)."""
    raw_s = str(raw_icon).strip() if isinstance(raw_icon, str) else ""
    explicit_pack = raw_s.lower().startswith(("pack:", "corp:", "brand:", "template:"))
    if (
        raw_s
        and pack_icon_ctx is not None
        and pack_icon_ctx.icons
        and extra_rels is not None
        and media_out is not None
        and media_counter is not None
    ):
        matched = match_harvested_icon(pack_icon_ctx.icons, raw_s)
        if matched is not None:
            pad = int(size * 0.14) if badge_fill else 0
            cloned = clone_harvested_icon_xml(
                pack_icon_ctx.src_parts,
                matched,
                x_emu=x + pad,
                y_emu=y + pad,
                w_emu=max(10_000, size - 2 * pad),
                h_emu=max(10_000, size - 2 * pad),
                next_shape_id_fn=seq.next,
                next_rel_id_fn=_make_rid_alloc(extra_rels),
                media_out=media_out,
                media_counter=media_counter,
                media_cache=pack_icon_ctx.media_cache,
            )
            if cloned is not None:
                ic_xml, added_rels = cloned
                extra_rels.extend(added_rels)
                if matched.icon_id not in pack_icon_ctx.used_icons:
                    pack_icon_ctx.used_icons.append(matched.icon_id)
                out: list[str] = []
                if badge_fill:
                    out.append(
                        _rect_shape(
                            seq,
                            f"{name_prefix}_Bg",
                            x,
                            y,
                            size,
                            size,
                            fill=badge_fill,
                            rounded=True,
                            radius_adj=22000,
                        )
                    )
                out.append(ic_xml)
                return out

    builtin_name = resolve_icon_name(raw_s) if raw_s else None
    if not builtin_name:
        builtin_name = fallback_builtin
    if explicit_pack:
        msg = f"slide pack icon {raw_s!r} was not found in the active slide pack; " + (
            f"fell back to built-in icon {builtin_name!r}" if builtin_name else "omitted"
        )
        if warnings is not None and msg not in warnings:
            warnings.append(msg)
        if pack_icon_ctx is not None and msg not in pack_icon_ctx.warnings:
            pack_icon_ctx.warnings.append(msg)
    if not builtin_name:
        return []
    return render_icon_shapes(
        seq,
        builtin_name,
        x,
        y,
        size,
        color=color,
        badge_fill=badge_fill,
        name_prefix=name_prefix,
    )
