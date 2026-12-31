from __future__ import annotations

import copy
import hashlib
import posixpath
from collections.abc import Callable

from lxml import etree as LET

from sandbox_mcp.pptx_templates.icon_rules import _SAFE_ICON_MEDIA_EXTS, _SCRUB_ICON_LOCAL_TAGS
from sandbox_mcp.pptx_templates.icon_shapes import (
    _el_cnvpr,
    _el_has_disallowed_icon_xml,
    _resolve_media_part_case_insensitive,
)
from sandbox_mcp.pptx_templates.layouts import HarvestedIcon
from sandbox_mcp.pptx_templates.package_paths import _parse_xml, _rel_path_for
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_ASVG, _NS_OREL, _NS_P, _NS_REL, MAX_IMAGE_BYTES


def _rel_map_for_slide(parts: dict[str, bytes], slide_part: str) -> dict[str, tuple[str, str, str]]:
    """Return `{rId: (type, target, target_mode)}` for `slide_part`."""
    rpath = _rel_path_for(slide_part)
    if rpath not in parts:
        return {}
    out: dict[str, tuple[str, str, str]] = {}
    try:
        for rel in _parse_xml(parts[rpath]).findall(f"{{{_NS_REL}}}Relationship"):
            rid = (rel.get("Id") or "").strip()
            rtype = (rel.get("Type") or "").strip()
            tgt = (rel.get("Target") or "").strip()
            tmode = (rel.get("TargetMode") or "").strip().lower()
            if rid:
                out[rid] = (rtype, tgt, tmode)
    except Exception:
        return {}
    return out


def _clean_and_place_clone(
    icon: HarvestedIcon,
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    next_shape_id_fn: Callable[[], int],
    cloned,
    added_rels: list[tuple[str, str]],
) -> tuple[str, list[tuple[str, str]]] | None:
    for ext_el in list(cloned.iter()):
        if not isinstance(ext_el.tag, str):
            continue
        par = ext_el.getparent()
        if (
            par is not None
            and isinstance(par.tag, str)
            and par.tag.rsplit("}", 1)[-1] == "extLst"
            and ext_el.tag.rsplit("}", 1)[-1] == "ext"
            and ext_el.find(f".//{{{_NS_ASVG}}}svgBlip") is None
        ):
            par.remove(ext_el)
    for ext_lst in list(cloned.iter()):
        if not isinstance(ext_lst.tag, str):
            continue
        if ext_lst.tag.rsplit("}", 1)[-1] == "extLst" and len(ext_lst) == 0:
            par = ext_lst.getparent()
            if par is not None:
                par.remove(ext_lst)

    root_cnv = _el_cnvpr(cloned)
    for cnv in cloned.findall(f".//{{{_NS_P}}}cNvPr"):
        cnv.set("id", str(next_shape_id_fn()))
    if root_cnv is not None:
        if icon.alt_text and not (root_cnv.get("descr") or "").strip():
            root_cnv.set("descr", icon.alt_text)
        if icon.label and not (root_cnv.get("title") or "").strip():
            root_cnv.set("title", icon.label)

    src_w = max(1, icon.width_emu)
    src_h = max(1, icon.height_emu)
    scale = min(w_emu / float(src_w), h_emu / float(src_h))
    fit_w = max(1, round(src_w * scale))
    fit_h = max(1, round(src_h * scale))
    fit_x = x_emu + (w_emu - fit_w) // 2
    fit_y = y_emu + (h_emu - fit_h) // 2

    tag = cloned.tag.rsplit("}", 1)[-1]
    pr = cloned.find(f"{{{_NS_P}}}grpSpPr") if tag == "grpSp" else cloned.find(f"{{{_NS_P}}}spPr")
    if pr is None:
        return None
    xfrm = pr.find(f"{{{_NS_A}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return None
    off.set("x", str(fit_x))
    off.set("y", str(fit_y))
    ext.set("cx", str(fit_w))
    ext.set("cy", str(fit_h))

    xml_str = LET.tostring(cloned, encoding="unicode")
    return xml_str, added_rels


def _find_icon_shape(icon: HarvestedIcon, sp_tree) -> LET._Element | None:
    target_el: LET._Element | None = None
    if 0 <= icon.shape_ordinal < len(sp_tree):
        cand_el = sp_tree[icon.shape_ordinal]
        cand_cnv = _el_cnvpr(cand_el)
        if cand_cnv is not None and (cand_cnv.get("id") or "").strip() == icon.shape_id:
            target_el = cand_el
    if target_el is None:
        for child in sp_tree:
            cnv = _el_cnvpr(child)
            if cnv is not None and (cnv.get("id") or "").strip() == icon.shape_id:
                target_el = child
                break
    return target_el


def _copy_icon_media(
    next_rel_id_fn: Callable[[], str],
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    media_cache: dict[str, str],
    ext,
    mbytes,
):
    digest = hashlib.sha256(mbytes).hexdigest()
    if digest in media_cache:
        dst_media = media_cache[digest]
    else:
        media_counter[0] += 1
        dst_media = f"ppt/media/corp_icon_{media_counter[0]}{ext}"
        media_cache[digest] = dst_media
        media_out.append((dst_media, mbytes))
    new_rid = next_rel_id_fn()
    return dst_media, new_rid


def clone_harvested_icon_xml(
    src_parts: dict[str, bytes],
    icon: HarvestedIcon,
    *,
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    next_shape_id_fn: Callable[[], int],
    next_rel_id_fn: Callable[[], str],
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    media_cache: dict[str, str],
) -> tuple[str, list[tuple[str, str]]] | None:
    """Losslessly clone a harvested corporate icon (`<p:sp>`, `<p:grpSp>`, or `<p:pic>` including SVG blips)
    from `src_parts` into a target bounding box `(x_emu, y_emu, w_emu, h_emu)`.

    - Scales proportionally centered inside `(x_emu, y_emu, w_emu, h_emu)` (for `<p:grpSp>`, updates outer
      `<a:xfrm>` while preserving `<a:chOff>`/`<a:chExt>` so nested vector shapes scale cleanly).
    - Assigns fresh unique `cNvPr/@id` recursively across all shapes.
    - Re-wires all embedded media (`a:blip/@r:embed` and `asvg:svgBlip/@r:embed`) with SHA-256 deduplication.
    - Scrubs hyperlinks and any unmapped `r:*` references so zero dangling relationships are introduced.
    - Preserves accessibility `descr` and `title` attributes.

    Returns `(xml_fragment_str, [(new_rid, "../media/...")])` or `None` if source element/media is unusable.
    """
    raw_slide = src_parts.get(icon.slide_part)
    if not raw_slide:
        return None
    try:
        sroot = _parse_xml(raw_slide)
    except Exception:
        return None
    sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return None

    target_el = _find_icon_shape(icon, sp_tree)
    if target_el is None or _el_has_disallowed_icon_xml(target_el):
        return None

    cloned = copy.deepcopy(target_el)
    src_rels = _rel_map_for_slide(src_parts, icon.slide_part)
    added_rels: list[tuple[str, str]] = []
    rid_remap: dict[str, str] = {}

    r_embed_attr = f"{{{_NS_OREL}}}embed"
    r_link_attr = f"{{{_NS_OREL}}}link"
    for el in list(cloned.iter()):
        if not isinstance(el.tag, str) or el.getparent() is None and el is not cloned:
            continue
        local = el.tag.rsplit("}", 1)[-1]
        if local in _SCRUB_ICON_LOCAL_TAGS:
            par = el.getparent()
            if par is not None:
                par.remove(el)
            continue
        if r_link_attr in el.attrib:
            del el.attrib[r_link_attr]
        if local in ("blip", "svgBlip"):
            old_rid = (el.attrib.get(r_embed_attr) or "").strip()
            if not old_rid:
                return None
            if old_rid in rid_remap:
                el.attrib[r_embed_attr] = rid_remap[old_rid]
                continue
            rel_info = src_rels.get(old_rid)
            if not rel_info or rel_info[2] == "external":
                return None
            src_media = _resolve_media_part_case_insensitive(src_parts, icon.slide_part, rel_info[1])
            if not src_media or src_media not in src_parts:
                return None
            ext = posixpath.splitext(src_media)[1].lower()
            if ext not in _SAFE_ICON_MEDIA_EXTS:
                return None
            mbytes = src_parts[src_media]
            if not mbytes or len(mbytes) > MAX_IMAGE_BYTES:
                return None
            dst_media, new_rid = _copy_icon_media(
                next_rel_id_fn, media_out, media_counter, media_cache, ext, mbytes
            )
            rid_remap[old_rid] = new_rid
            el.attrib[r_embed_attr] = new_rid
            added_rels.append((new_rid, f"../media/{posixpath.basename(dst_media)}"))

    valid_new_rids = set(rid_remap.values())
    for el in list(cloned.iter()):
        if not isinstance(el.tag, str):
            continue
        for ak, av in list(el.attrib.items()):
            if "relationships" in ak.lower() and av not in valid_new_rids:
                del el.attrib[ak]
    return _clean_and_place_clone(icon, x_emu, y_emu, w_emu, h_emu, next_shape_id_fn, cloned, added_rels)
