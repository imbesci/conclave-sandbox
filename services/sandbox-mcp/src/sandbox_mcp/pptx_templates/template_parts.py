from __future__ import annotations

import re
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_templates.layouts import LayoutSpec
from sandbox_mcp.pptx_templates.package_paths import _parse_xml, _rel_path_for, _resolve_target
from sandbox_mcp.pptx_templates.shape_reading import (
    _compute_content_box,
    _extract_bg_hex,
    _extract_footer_text_boxes,
    _extract_pic_boxes,
    _extract_placeholders,
    _infer_layout_role,
)
from sandbox_mcp.pptx_templates.theme_reading import (
    _apply_clr_map_override,
    _default_clr_map,
    _parse_theme_xml,
)
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_OREL, _NS_P, _NS_P14, _NS_REL, _REL_SLIDE_MASTER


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


def _read_master_layouts(parts: dict[str, bytes], slide_h, ordered_masters: list[str]):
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

    return _read_master_layouts(parts, slide_h, ordered_masters)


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
