from __future__ import annotations

import re
from collections import Counter
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_templates.colors import (
    _hex_to_hsl,
    contrast_ratio,
    is_dark_color,
    normalize_hex,
    relative_luminance,
)
from sandbox_mcp.pptx_templates.icon_harvesting import harvest_pptx_icons
from sandbox_mcp.pptx_templates.layouts import LayoutSpec, TemplateCatalog
from sandbox_mcp.pptx_templates.package_paths import (
    _DEFAULT_OFFICE_ACCENTS,
    _parse_xml,
    _rel_path_for,
    _resolve_target,
)
from sandbox_mcp.pptx_templates.shape_reading import (
    _aspect_label,
    _compute_content_box,
    _extract_bg_hex,
    _extract_footer_text_boxes,
    _extract_pic_boxes,
    _extract_placeholders,
    _extract_solid_fill_hex,
    _infer_layout_role,
)
from sandbox_mcp.pptx_templates.theme_reading import (
    _apply_clr_map_override,
    _default_clr_map,
    _parse_theme_xml,
)
from sandbox_mcp.pptx_templates.xml_names import (
    _NS_A,
    _NS_CT,
    _NS_OREL,
    _NS_P,
    _NS_P14,
    _NS_REL,
    _REL_SLIDE_LAYOUT,
    _REL_SLIDE_MASTER,
    _TEMPLATE_MAIN_CTS,
)


def _remove_section_lst(pres_root: LET._Element) -> None:
    """Remove stale `<p14:sectionLst>` along with its enclosing `<p:ext>` (and empty `<p:extLst>`)."""
    for sec_lst in list(pres_root.findall(f".//{{{_NS_P14}}}sectionLst")):
        ext_el = sec_lst.getparent()
        if ext_el is None:
            continue
        ext_lst = ext_el.getparent()
        if ext_el.tag == f"{{{_NS_P}}}ext" and ext_lst is not None:
            ext_lst.remove(ext_el)
            if len(ext_lst) == 0 and ext_lst.getparent() is not None:
                ext_lst.getparent().remove(ext_lst)
        else:
            ext_el.remove(sec_lst)


def _read_masters(
    parts: dict[str, bytes], slide_h, pres_root: LET._Element | None, pres_rels: dict[str, tuple[str, str]]
):
    if "ppt/_rels/presentation.xml.rels" in parts:
        try:
            rroot = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
            for rel in rroot.findall(f"{{{_NS_REL}}}Relationship"):
                rid = rel.get("Id", "")
                rtype = rel.get("Type", "")
                tgt = _resolve_target("ppt/presentation.xml", rel.get("Target", ""))
                if rid and tgt:
                    pres_rels[rid] = (rtype, tgt)
        except Exception:
            pass

    ordered_masters: list[str] = []
    if pres_root is not None:
        for sm_id in pres_root.findall(f"{{{_NS_P}}}sldMasterIdLst/{{{_NS_P}}}sldMasterId"):
            rid = sm_id.get(f"{{{_NS_OREL}}}id", "")
            if rid in pres_rels and pres_rels[rid][1] in parts and pres_rels[rid][1] not in ordered_masters:
                ordered_masters.append(pres_rels[rid][1])
    for k in sorted(parts):
        if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", k) and k not in ordered_masters:
            ordered_masters.append(k)

    fallback_themes = sorted(k for k in parts if re.fullmatch(r"ppt/theme/theme\d+\.xml", k))
    default_theme_part = fallback_themes[0] if fallback_themes else None

    master_info: dict[str, dict[str, Any]] = {}
    ordered_layout_parts: list[tuple[str, str]] = []
    seen_layouts: set[str] = set()

    for mpart in ordered_masters:
        m_rels: dict[str, tuple[str, str]] = {}
        m_theme_part: str | None = None
        mr_path = _rel_path_for(mpart)
        if mr_path in parts:
            try:
                for rel in _parse_xml(parts[mr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                    rid = rel.get("Id", "")
                    rtype = rel.get("Type", "")
                    tgt = _resolve_target(mpart, rel.get("Target", ""))
                    if rid and tgt:
                        m_rels[rid] = (rtype, tgt)
                        if rtype.endswith("/theme") and tgt in parts and m_theme_part is None:
                            m_theme_part = tgt
            except Exception:
                pass
        if m_theme_part is None:
            m_theme_part = default_theme_part
        if m_theme_part and m_theme_part in parts:
            t_name, c_scheme, maj_f, min_f = _parse_theme_xml(parts[m_theme_part])
        else:
            t_name, c_scheme, maj_f, min_f = "Office", {}, "Calibri", "Calibri"

        c_map = _default_clr_map()
        m_bg: str | None = None
        m_ph_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]] = {}
        m_pic_boxes: tuple[tuple[int, int, int, int], ...] = ()
        m_footer_boxes: tuple[tuple[int, int, int, int], ...] = ()
        mroot: LET._Element | None = None
        try:
            mroot = _parse_xml(parts[mpart])
            cm = mroot.find(f"{{{_NS_P}}}clrMap")
            if cm is not None:
                for k in list(c_map.keys()):
                    v = cm.get(k)
                    if v:
                        c_map[k] = v
            m_bg = _extract_bg_hex(mroot, c_scheme, c_map)
            for mph in _extract_placeholders(mroot):
                if mph.cx > 0 and mph.cy > 0:
                    m_ph_bounds[(mph.ph_type, mph.idx)] = (mph.x, mph.y, mph.cx, mph.cy)
                    m_ph_bounds.setdefault((mph.ph_type, None), (mph.x, mph.y, mph.cx, mph.cy))
            m_pic_boxes = _extract_pic_boxes(mroot)
            m_footer_boxes = _extract_footer_text_boxes(mroot, slide_h)
            for lid in mroot.findall(f"{{{_NS_P}}}sldLayoutIdLst/{{{_NS_P}}}sldLayoutId"):
                rid = lid.get(f"{{{_NS_OREL}}}id", "")
                if rid in m_rels and m_rels[rid][1] in parts:
                    lpart = m_rels[rid][1]
                    if lpart not in seen_layouts:
                        seen_layouts.add(lpart)
                        ordered_layout_parts.append((lpart, mpart))
        except Exception:
            pass

        master_info[mpart] = {
            "theme_part": m_theme_part,
            "theme_name": t_name,
            "clr_scheme": c_scheme,
            "clr_map": c_map,
            "major_font": maj_f,
            "minor_font": min_f,
            "bg_hex": m_bg,
            "ph_bounds": m_ph_bounds,
            "pic_boxes": m_pic_boxes,
            "footer_boxes": m_footer_boxes,
            "mroot": mroot,
        }
    return ordered_masters, default_theme_part, master_info, ordered_layout_parts, seen_layouts


def _read_layouts(
    parts: dict[str, bytes],
    slide_w,
    slide_h,
    master_info: dict[str, dict[str, Any]],
    ordered_layout_parts: list[tuple[str, str]],
    primary_m,
    clr_scheme,
    clr_map,
    major_font,
    minor_font,
    master_bg_hex,
):
    layouts: list[LayoutSpec] = []
    layout_by_part: dict[str, LayoutSpec] = {}
    for idx, (lpart, hint_master) in enumerate(ordered_layout_parts):
        try:
            owner_master = hint_master
            lr_path = _rel_path_for(lpart)
            if lr_path in parts:
                try:
                    for rel in _parse_xml(parts[lr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                        if rel.get("Type") == _REL_SLIDE_MASTER:
                            mtgt = _resolve_target(lpart, rel.get("Target", ""))
                            if mtgt in master_info:
                                owner_master = mtgt
                            break
                except Exception:
                    pass

            minfo = master_info.get(owner_master) or primary_m
            l_clr_scheme = minfo.get("clr_scheme", clr_scheme)
            l_base_map = minfo.get("clr_map", clr_map)
            l_maj_font = minfo.get("major_font", major_font)
            l_min_font = minfo.get("minor_font", minor_font)
            l_m_bg = minfo.get("bg_hex", master_bg_hex)
            l_m_ph_bounds = minfo.get("ph_bounds", {})
            l_m_pics = minfo.get("pic_boxes", ())
            l_m_ftrs = minfo.get("footer_boxes", ())

            lroot = _parse_xml(parts[lpart])
            l_clr_map = _apply_clr_map_override(l_base_map, lroot)
            csld = lroot.find(f"{{{_NS_P}}}cSld")
            lname = ((csld.get("name") if csld is not None else "") or f"Layout {idx + 1}").strip()[
                :80
            ] or f"Layout {idx + 1}"
            ltype = (lroot.get("type") or "").strip()[:32]
            lbg = _extract_bg_hex(lroot, l_clr_scheme, l_clr_map)
            if lbg is None and minfo.get("mroot") is not None:
                lbg = _extract_bg_hex(minfo["mroot"], l_clr_scheme, l_clr_map)
            if lbg is None:
                lbg = l_m_bg
            phs = _extract_placeholders(lroot, l_m_ph_bounds)
            role = _infer_layout_role(ltype, lname, phs, slide_w=slide_w, slide_h=slide_h)
            cbox = _compute_content_box(slide_w, slide_h, phs)
            l_pics = tuple(list(l_m_pics) + list(_extract_pic_boxes(lroot)))
            l_ftrs = tuple(list(l_m_ftrs) + list(_extract_footer_text_boxes(lroot, slide_h)))
            spec = LayoutSpec(
                index=idx,
                name=lname,
                layout_type=ltype,
                role=role,
                part=lpart,
                master_part=owner_master,
                bg_hex=lbg,
                placeholders=tuple(phs),
                content_box=cbox,
                clr_scheme=dict(l_clr_scheme),
                clr_map=dict(l_clr_map),
                major_font=l_maj_font,
                minor_font=l_min_font,
                master_pic_boxes=l_pics,
                master_footer_boxes=l_ftrs,
            )
            layouts.append(spec)
            layout_by_part[lpart] = spec
        except Exception:
            continue
    return layouts, layout_by_part


def _add_sample_slide(sample_slides: list[dict[str, Any]], si, sroot, slayout: LayoutSpec | None) -> None:
    sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    shapes_n = len(sp_tree.findall(f".//{{{_NS_P}}}sp")) if sp_tree is not None else 0
    tables_n = len(sroot.findall(f".//{{{_NS_A}}}tbl"))
    pics_n = len(sroot.findall(f".//{{{_NS_P}}}pic"))

    title_preview = ""
    for t_el in sroot.findall(f".//{{{_NS_A}}}t"):
        txt = (t_el.text or "").strip()
        if txt:
            title_preview = txt[:80]
            break

    sample_slides.append(
        {
            "slide_index": si,
            "layout_name": (slayout.name if slayout else "Unknown")[:80],
            "layout_role": slayout.role if slayout else "blank",
            "title": title_preview,
            "shape_count": shapes_n,
            "table_count": tables_n,
            "image_count": pics_n,
        }
    )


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

    layouts, layout_by_part = _read_layouts(
        parts,
        slide_w,
        slide_h,
        master_info,
        ordered_layout_parts,
        primary_m,
        clr_scheme,
        clr_map,
        major_font,
        minor_font,
        master_bg_hex,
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
            theme_name,
            clr_scheme,
            clr_map,
            major_font,
            minor_font,
            master_bg_hex,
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
        theme_name=theme_name,
        theme_part=theme_part,
        master_part=master_part,
        clr_scheme=clr_scheme,
        clr_map=clr_map,
        major_font=major_font,
        minor_font=minor_font,
        master_bg_hex=master_bg_hex,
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
