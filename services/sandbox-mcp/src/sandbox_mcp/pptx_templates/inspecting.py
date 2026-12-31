from __future__ import annotations

import re
from typing import Any, NamedTuple

from lxml import etree as LET

from sandbox_mcp.pptx_templates.deck_style import _detect_deck_style, _mark_icon_sheets
from sandbox_mcp.pptx_templates.icon_harvesting import harvest_pptx_icons
from sandbox_mcp.pptx_templates.layouts import TemplateCatalog
from sandbox_mcp.pptx_templates.package_paths import _parse_xml
from sandbox_mcp.pptx_templates.shape_reading import _aspect_label
from sandbox_mcp.pptx_templates.template_parts import _read_layouts, _read_masters
from sandbox_mcp.pptx_templates.theme_reading import _default_clr_map, _parse_theme_xml
from sandbox_mcp.pptx_templates.xml_names import _NS_CT, _NS_OREL, _NS_P, _TEMPLATE_MAIN_CTS


def _read_extra_layouts(parts: dict[str, bytes], ordered_layout_parts, seen_layouts, master_part) -> None:
    extra_layouts = sorted(
        (
            k
            for k in parts
            if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", k) and k not in seen_layouts
        ),
        key=lambda p: int(re.search(r"(\d+)\.xml$", p).group(1)),
    )
    for k in extra_layouts:
        seen_layouts.add(k)
        ordered_layout_parts.append((k, master_part or ""))


class _DeckLook(NamedTuple):
    theme_part: str | None
    theme_name: str
    clr_scheme: dict[str, str]
    clr_map: dict[str, str]
    major_font: str
    minor_font: str
    master_bg_hex: str | None


class _DeckMasters(NamedTuple):
    master_part: str | None
    primary: dict[str, Any]
    master_info: dict[str, dict[str, Any]]
    layout_parts: list[tuple[str, str]]


def _describe_template(
    parts: dict[str, bytes],
    slide_size: tuple[int, int],
    is_template: bool,
    pres_root: LET._Element | None,
    pres_rels: dict[str, tuple[str, str]],
    masters: _DeckMasters,
    look: _DeckLook,
) -> TemplateCatalog:
    slide_w, slide_h = slide_size
    layouts, layout_by_part = _read_layouts(
        parts,
        slide_w,
        slide_h,
        masters.master_info,
        masters.layout_parts,
        masters.primary,
        look.clr_scheme,
        look.clr_map,
        look.major_font,
        look.minor_font,
        look.master_bg_hex,
    )

    ordered_slides: list[str] = []
    if pres_root is not None:
        for sid_el in pres_root.findall(f"{{{_NS_P}}}sldIdLst/{{{_NS_P}}}sldId"):
            rid = sid_el.get(f"{{{_NS_OREL}}}id", "")
            if rid in pres_rels and pres_rels[rid][1] in parts:
                ordered_slides.append(pres_rels[rid][1])

    sample_slides: list[dict[str, Any]] = []
    detected_palette, detected_bg, detected_fonts, detected_text_hex, detected_surface_hex, styling_mode = (
        _detect_deck_style(
            parts,
            look.theme_name,
            look.clr_scheme,
            look.clr_map,
            look.major_font,
            look.minor_font,
            look.master_bg_hex,
            layouts,
            layout_by_part,
            ordered_slides,
            sample_slides,
        )
    )

    icons, icon_sheet_counts = harvest_pptx_icons(parts, ordered_slides, slide_w, slide_h)
    sample_by_idx = {int(s["slide_index"]): s for s in sample_slides}
    _mark_icon_sheets(parts, ordered_slides, sample_slides, icon_sheet_counts, sample_by_idx)

    return TemplateCatalog(
        slide_w=slide_w,
        slide_h=slide_h,
        aspect=_aspect_label(slide_w, slide_h),
        is_template=is_template,
        theme_name=look.theme_name,
        theme_part=look.theme_part,
        master_part=masters.master_part,
        clr_scheme=look.clr_scheme,
        clr_map=look.clr_map,
        major_font=look.major_font,
        minor_font=look.minor_font,
        master_bg_hex=look.master_bg_hex,
        styling_mode=styling_mode,
        detected_slide_palette=detected_palette,
        detected_slide_bg=detected_bg,
        detected_surface_hex=detected_surface_hex,
        detected_text_hex=detected_text_hex,
        detected_fonts=detected_fonts,
        layouts=layouts,
        sample_slides=sample_slides,
        icons=icons,
    )


def inspect_pptx_template(parts: dict[str, bytes]) -> TemplateCatalog:
    """Inspect a `.pptx`/`.potx` archive's parts to extract all Slide Masters, Themes, Layouts, and styling signals."""
    slide_w, slide_h = 12_192_000, 6_858_000
    is_template = False

    if "[Content_Types].xml" in parts:
        try:
            ct_root = _parse_xml(parts["[Content_Types].xml"])
            for ov in ct_root.findall(f"{{{_NS_CT}}}Override"):
                if (ov.get("ContentType") or "").lower() in _TEMPLATE_MAIN_CTS:
                    is_template = True
                    break
        except Exception:
            pass

    pres_root: LET._Element | None = None
    pres_rels: dict[str, tuple[str, str]] = {}
    if "ppt/presentation.xml" in parts:
        try:
            pres_root = _parse_xml(parts["ppt/presentation.xml"])
            sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
            if sld_sz is not None:
                cw = int(sld_sz.get("cx", str(slide_w)))
                ch = int(sld_sz.get("cy", str(slide_h)))
                if 1_000_000 <= cw <= 50_000_000 and 1_000_000 <= ch <= 50_000_000:
                    slide_w, slide_h = cw, ch
        except Exception:
            pass

    ordered_masters, default_theme_part, master_info, ordered_layout_parts, seen_layouts = _read_masters(
        parts, slide_h, pres_root, pres_rels
    )

    master_part = ordered_masters[0] if ordered_masters else None
    primary_m = master_info.get(master_part or "", {})
    theme_part = primary_m.get("theme_part") or default_theme_part
    if primary_m:
        theme_name = primary_m["theme_name"]
        clr_scheme = primary_m["clr_scheme"]
        clr_map = primary_m["clr_map"]
        major_font = primary_m["major_font"]
        minor_font = primary_m["minor_font"]
        master_bg_hex = primary_m["bg_hex"]
    elif theme_part and theme_part in parts:
        theme_name, clr_scheme, major_font, minor_font = _parse_theme_xml(parts[theme_part])
        clr_map = _default_clr_map()
        master_bg_hex = None
    else:
        theme_name, clr_scheme, major_font, minor_font = "Office", {}, "Calibri", "Calibri"
        clr_map = _default_clr_map()
        master_bg_hex = None

    _read_extra_layouts(parts, ordered_layout_parts, seen_layouts, master_part)

    masters = _DeckMasters(master_part, primary_m, master_info, ordered_layout_parts)
    look = _DeckLook(theme_part, theme_name, clr_scheme, clr_map, major_font, minor_font, master_bg_hex)
    return _describe_template(parts, (slide_w, slide_h), is_template, pres_root, pres_rels, masters, look)
