from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_render.limits import _local
from sandbox_mcp.pptx_templates.colors import normalize_hex
from sandbox_mcp.pptx_templates.package_paths import _SYS_CLR_DEFAULTS
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def _hex_to_rgba(hx: str, alpha: int = 255) -> tuple[int, int, int, int]:
    clean = normalize_hex(hx) or "000000"
    return int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16), max(0, min(255, alpha))


def _apply_color_transforms(hx: str, clr_el: LET._Element) -> tuple[str, int]:
    """Apply OOXML `<a:tint>`, `<a:shade>`, `<a:lumMod>`, `<a:lumOff>`, and `<a:alpha>` modifiers."""
    clean = normalize_hex(hx) or "000000"
    r, g, b = int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16)
    alpha = 255
    for ch in clr_el:
        loc = _local(ch.tag)
        raw_v = _safe_int(ch.get("val"), -999_999_999)
        if raw_v == -999_999_999:
            continue
        v = raw_v / 100_000.0
        if loc == "alpha":
            alpha = max(0, min(255, round(255 * v)))
        elif loc == "tint":
            r = round(r * v + 255 * (1.0 - v))
            g = round(g * v + 255 * (1.0 - v))
            b = round(b * v + 255 * (1.0 - v))
        elif loc in ("shade", "lumMod"):
            r = round(r * v)
            g = round(g * v)
            b = round(b * v)
        elif loc == "lumOff":
            off = round(255 * v)
            r, g, b = r + off, g + off, b + off
    r, g, b = max(0, min(255, r)), max(0, min(255, g)), max(0, min(255, b))
    return f"{r:02X}{g:02X}{b:02X}", alpha


def _resolve_color_el(
    parent: LET._Element | None,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
) -> tuple[str, int] | None:
    if parent is None:
        return None
    for ch in parent:
        loc = _local(ch.tag)
        base_hx: str | None = None
        if loc == "srgbClr":
            base_hx = normalize_hex(ch.get("val"))
        elif loc == "schemeClr":
            slot = (ch.get("val") or "").strip()
            mapped = clr_map.get(slot, slot)
            base_hx = clr_scheme.get(mapped) or clr_scheme.get(slot)
        elif loc == "sysClr":
            base_hx = normalize_hex(ch.get("lastClr")) or _SYS_CLR_DEFAULTS.get((ch.get("val") or "").lower())
        if base_hx:
            return _apply_color_transforms(base_hx, ch)
    return None


def _resolve_fill(
    el: LET._Element | None,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
) -> tuple[str, int] | None:
    if el is None:
        return None
    if el.find(f"{{{_NS_A}}}noFill") is not None:
        return None
    sf = el.find(f"{{{_NS_A}}}solidFill")
    if sf is not None:
        return _resolve_color_el(sf, clr_scheme, clr_map)
    gf = el.find(f"{{{_NS_A}}}gradFill")
    if gf is not None:
        gs = gf.find(f"{{{_NS_A}}}gsLst/{{{_NS_A}}}gs")
        if gs is not None:
            return _resolve_color_el(gs, clr_scheme, clr_map)
    return None


def _resolve_bg_color(
    root: LET._Element | None, clr_scheme: dict[str, str], clr_map: dict[str, str]
) -> str | None:
    if root is None:
        return None
    bg = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}bg")
    if bg is None:
        return None
    bg_pr = bg.find(f"{{{_NS_P}}}bgPr")
    if bg_pr is not None:
        res = _resolve_fill(bg_pr, clr_scheme, clr_map)
        if res:
            return res[0]
    bg_ref = bg.find(f"{{{_NS_P}}}bgRef")
    if bg_ref is not None:
        res = _resolve_color_el(bg_ref, clr_scheme, clr_map)
        if res:
            return res[0]
    return None
