from __future__ import annotations

import html as html_mod
from typing import Any

from sandbox_mcp.pptx_icons.catalog import ICON_CATALOG
from sandbox_mcp.pptx_icons.names import resolve_icon_name
from sandbox_mcp.pptx_icons.paths import _GRID, _HEX_RE, _VALID_SCHEME_CLRS, _XML_CTRL_RE


def _clr_xml(color: str) -> str:
    """Emit either `<a:schemeClr val="..."/>` (for `scheme:<slot>`) or `<a:srgbClr val="RRGGBB"/>`."""
    c = (color or "").strip()
    if c.lower().startswith("scheme:"):
        slot = c.split(":", 1)[1].strip()
        if slot in _VALID_SCHEME_CLRS:
            return f'<a:schemeClr val="{slot}"/>'
    h = c.lstrip("#").upper()
    if not _HEX_RE.fullmatch(h):
        h = "2563EB"
    return f'<a:srgbClr val="{h}"/>'


def _esc_attr(val: Any) -> str:
    return html_mod.escape(_XML_CTRL_RE.sub("", str(val if val is not None else "")), quote=True)


def render_icon_shapes(
    seq: Any,
    icon_name: str,
    x: int,
    y: int,
    size: int,
    *,
    color: str,
    badge_fill: str | None = None,
    badge_border: str | None = None,
    badge_shape: str = "roundRect",
    name_prefix: str = "Icon",
) -> list[str]:
    """Emit native DrawingML vector shape XML (`<p:sp>`) for a corporate icon at `(x, y, size, size)`.

    Returns an empty list if `icon_name` cannot be resolved.
    """
    canonical = resolve_icon_name(icon_name)
    if not canonical:
        return []
    ic = ICON_CATALOG[canonical]
    shapes: list[str] = []

    icon_x, icon_y, icon_sz = x, y, size
    if badge_fill:
        if badge_shape == "ellipse":
            geom = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        else:
            geom = '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 22000"/></a:avLst></a:prstGeom>'
        ln_xml = (
            f'<a:ln w="9525"><a:solidFill>{_clr_xml(badge_border)}</a:solidFill></a:ln>'
            if badge_border
            else "<a:ln><a:noFill/></a:ln>"
        )
        shapes.append(
            "<p:sp>"
            f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(f"{name_prefix}_Badge_{canonical}")}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr>"
            f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{size}" cy="{size}"/></a:xfrm>'
            f"{geom}<a:solidFill>{_clr_xml(badge_fill)}</a:solidFill>{ln_xml}"
            "</p:spPr>"
            '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
            "</p:sp>"
        )
        pad = int(size * 0.22)
        icon_x = x + pad
        icon_y = y + pad
        icon_sz = max(40_000, size - 2 * pad)

    clr = _clr_xml(color)
    stroke_w = max(12_700, min(38_100, int(icon_sz * 0.08)))

    if ic.strokes:
        path_elems = "".join(
            f'<a:path w="{_GRID}" h="{_GRID}" fill="none" stroke="1">{p}</a:path>' for p in ic.strokes
        )
        shapes.append(
            "<p:sp>"
            f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(f"{name_prefix}_{canonical}")}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr>"
            f'<a:xfrm><a:off x="{icon_x}" y="{icon_y}"/><a:ext cx="{icon_sz}" cy="{icon_sz}"/></a:xfrm>'
            '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
            f"<a:pathLst>{path_elems}</a:pathLst></a:custGeom>"
            "<a:noFill/>"
            f'<a:ln w="{stroke_w}" cap="rnd"><a:solidFill>{clr}</a:solidFill><a:round/></a:ln>'
            "</p:spPr>"
            '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
            "</p:sp>"
        )

    if ic.fills:
        fill_elems = "".join(
            f'<a:path w="{_GRID}" h="{_GRID}" fill="norm" stroke="0">{p}</a:path>' for p in ic.fills
        )
        shapes.append(
            "<p:sp>"
            f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(f"{name_prefix}_{canonical}_Fill")}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr>"
            f'<a:xfrm><a:off x="{icon_x}" y="{icon_y}"/><a:ext cx="{icon_sz}" cy="{icon_sz}"/></a:xfrm>'
            '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
            f"<a:pathLst>{fill_elems}</a:pathLst></a:custGeom>"
            f"<a:solidFill>{clr}</a:solidFill>"
            "<a:ln><a:noFill/></a:ln>"
            "</p:spPr>"
            '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
            "</p:sp>"
        )

    return shapes
