from __future__ import annotations

from collections import Counter
from typing import Any

from sandbox_mcp.pptx_templates.colors import (
    _hex_to_hsl,
    contrast_ratio,
    is_dark_color,
    normalize_hex,
    relative_luminance,
)
from sandbox_mcp.pptx_templates.layouts import LayoutSpec
from sandbox_mcp.pptx_templates.package_paths import (
    _DEFAULT_OFFICE_ACCENTS,
    _parse_xml,
    _rel_path_for,
    _resolve_target,
)
from sandbox_mcp.pptx_templates.shape_reading import _extract_bg_hex, _extract_solid_fill_hex
from sandbox_mcp.pptx_templates.template_parts import _add_sample_slide
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P, _NS_REL, _REL_SLIDE_LAYOUT


def _detect_text_and_surface_colors(
    clr_scheme,
    clr_map,
    master_bg_hex,
    shape_fill_counter: Counter[str],
    text_color_counter: Counter[str],
    detected_bg,
):
    eff_det_bg = detected_bg or master_bg_hex or clr_scheme.get(clr_map.get("bg1", "lt1")) or "FFFFFF"
    detected_text_hex: str | None = None
    for tc, _ in text_color_counter.most_common(8):
        if contrast_ratio(tc, eff_det_bg) >= 3.5:
            detected_text_hex = tc
            break
    detected_surface_hex: str | None = None
    eff_bg_dark = is_dark_color(eff_det_bg)
    eff_bg_lum = relative_luminance(eff_det_bg)
    bg_h, _, _ = _hex_to_hsl(eff_det_bg)
    for sc, _ in shape_fill_counter.most_common(12):
        if sc == eff_det_bg or is_dark_color(sc) != eff_bg_dark:
            continue
        sr, sg, sb = int(sc[0:2], 16) / 255.0, int(sc[2:4], 16) / 255.0, int(sc[4:6], 16) / 255.0
        chroma = max(sr, sg, sb) - min(sr, sg, sb)
        sc_h, _, _ = _hex_to_hsl(sc)
        hue_diff = min(abs(sc_h - bg_h), 360.0 - abs(sc_h - bg_h))
        if chroma > 0.22 and not (chroma <= 0.30 and hue_diff <= 42.0):
            continue
        sc_lum = relative_luminance(sc)
        if not eff_bg_dark:
            if sc_lum >= 0.82 and sc_lum > eff_bg_lum + 0.06:
                detected_surface_hex = sc
                break
        else:
            if sc_lum <= 0.25 and abs(sc_lum - eff_bg_lum) >= 0.015:
                detected_surface_hex = sc
                break
    return detected_text_hex, detected_surface_hex


def _mark_icon_sheets(
    parts: dict[str, bytes],
    ordered_slides: list[str],
    sample_slides: list[dict[str, Any]],
    icon_sheet_counts,
    sample_by_idx,
) -> None:
    for s_idx, cnt in sorted(icon_sheet_counts.items()):
        if s_idx in sample_by_idx:
            sample_by_idx[s_idx]["is_icon_sheet"] = True
            sample_by_idx[s_idx]["icon_count"] = cnt
        elif len(sample_slides) < 30:
            spath = ordered_slides[s_idx]
            title_preview = ""
            try:
                sroot = _parse_xml(parts[spath])
                for t_el in sroot.findall(f".//{{{_NS_A}}}t"):
                    txt = (t_el.text or "").strip()
                    if txt:
                        title_preview = txt[:80]
                        break
            except Exception:
                pass
            sample_slides.append(
                {
                    "slide_index": s_idx,
                    "layout_name": "Icon Library",
                    "layout_role": "blank",
                    "title": title_preview or "Corporate Icons",
                    "is_icon_sheet": True,
                    "icon_count": cnt,
                }
            )


def _count_slide_style(
    clr_scheme,
    clr_map,
    fill_counter: Counter[str],
    shape_fill_counter: Counter[str],
    text_color_counter: Counter[str],
    font_counter: Counter[str],
    sroot,
) -> None:
    for srgb in sroot.findall(f".//{{{_NS_A}}}solidFill/{{{_NS_A}}}srgbClr")[:120]:
        h = normalize_hex(srgb.get("val"))
        if h and h not in ("FFFFFF", "000000"):
            fill_counter[h] += 1
    for sp_pr in sroot.findall(f".//{{{_NS_P}}}spPr")[:100]:
        h = _extract_solid_fill_hex(sp_pr, clr_scheme, clr_map)
        if h:
            shape_fill_counter[h] += 1
    for rpr in sroot.findall(f".//{{{_NS_A}}}rPr")[:120]:
        h = _extract_solid_fill_hex(rpr, clr_scheme, clr_map)
        if h:
            text_color_counter[h] += 1
    for lat in sroot.findall(f".//{{{_NS_A}}}latin")[:120]:
        tf = (lat.get("typeface") or "").strip()[:64]
        if tf and not tf.startswith("+"):
            font_counter[tf] += 1


def _detect_deck_style(
    parts: dict[str, bytes],
    theme_name,
    clr_scheme,
    clr_map,
    major_font,
    minor_font,
    master_bg_hex,
    layouts,
    layout_by_part,
    ordered_slides: list[str],
    sample_slides: list[dict[str, Any]],
):
    bg_counter: Counter[str] = Counter()
    content_bg_counter: Counter[str] = Counter()
    fill_counter: Counter[str] = Counter()
    shape_fill_counter: Counter[str] = Counter()
    text_color_counter: Counter[str] = Counter()
    font_counter: Counter[str] = Counter()
    blank_slide_count = 0

    for si, spath in enumerate(ordered_slides[:20]):
        try:
            sroot = _parse_xml(parts[spath])
        except Exception:
            continue
        slayout: LayoutSpec | None = None
        sr_path = _rel_path_for(spath)
        if sr_path in parts:
            try:
                for rel in _parse_xml(parts[sr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                    if rel.get("Type") == _REL_SLIDE_LAYOUT:
                        ltgt = _resolve_target(spath, rel.get("Target", ""))
                        slayout = layout_by_part.get(ltgt)
                        break
            except Exception:
                pass
        if slayout is None or slayout.role == "blank":
            blank_slide_count += 1

        _add_sample_slide(sample_slides, si, sroot, slayout)

        if si < 10:
            sbg = _extract_bg_hex(sroot, clr_scheme, clr_map)
            eff_sbg = sbg or (slayout.bg_hex if slayout and slayout.bg_hex else None) or master_bg_hex
            if eff_sbg:
                bg_counter[eff_sbg] += 1
                if si >= 1:
                    content_bg_counter[eff_sbg] += 1
            _count_slide_style(
                clr_scheme, clr_map, fill_counter, shape_fill_counter, text_color_counter, font_counter, sroot
            )

    detected_palette = [c for c, _ in fill_counter.most_common(10)]
    detected_bg = (
        content_bg_counter.most_common(1)[0][0]
        if content_bg_counter
        else (bg_counter.most_common(1)[0][0] if bg_counter else None)
    )
    detected_fonts = [f for f, _ in font_counter.most_common(8)]

    detected_text_hex, detected_surface_hex = _detect_text_and_surface_colors(
        clr_scheme, clr_map, master_bg_hex, shape_fill_counter, text_color_counter, detected_bg
    )

    has_typed_layouts = any(
        l.role in ("cover", "content", "section", "two_column", "title_only") and l.placeholders
        for l in layouts
    )
    accents_set = {clr_scheme.get(f"accent{i}") for i in range(1, 7) if clr_scheme.get(f"accent{i}")}
    looks_default_office = (not accents_set or accents_set.issubset(_DEFAULT_OFFICE_ACCENTS)) and (
        major_font.lower() in ("calibri", "calibri light", "aptos display", "aptos")
        or (major_font.lower() == "arial" and theme_name.strip().lower() in ("office theme", "office"))
    )
    sample_n = len(ordered_slides[:20])
    most_blank_slides = bool(sample_n) and blank_slide_count >= max(1, int(sample_n * 0.75))
    theme_bg1 = master_bg_hex or clr_scheme.get(clr_map.get("bg1", "lt1")) or "FFFFFF"
    theme_font_set = {major_font.lower(), minor_font.lower()}
    diverges_from_theme = (
        not has_typed_layouts
        and detected_bg is not None
        and detected_bg != theme_bg1
        and (not detected_fonts or detected_fonts[0].lower() not in theme_font_set)
    )
    if (fill_counter or text_color_counter) and (
        ((not has_typed_layouts or most_blank_slides) and looks_default_office) or diverges_from_theme
    ):
        styling_mode = "slide_shapes"
    else:
        styling_mode = "theme_master"
    return (
        detected_palette,
        detected_bg,
        detected_fonts,
        detected_text_hex,
        detected_surface_hex,
        styling_mode,
    )
