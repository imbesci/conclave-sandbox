from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.audit.content_types import _resolve_ooxml_rel_target
from sandbox_mcp.office.pptx.base_parts import _PPTX_SLIDE_RELS
from sandbox_mcp.office.pptx.media import _REL_IMAGE, _ensure_pptx_media_content_types
from sandbox_mcp.office.pptx.slide_parts import _insert_into_sp_tree
from sandbox_mcp.office.pptx.slide_xml import _xml_esc_attr
from sandbox_mcp.office.pptx.text_edits import _referenced_targets_across_rels
from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import _NS_A, _NS_OREL, _NS_P, _NS_REL
from sandbox_mcp.pptx_templates.images import fit_image_box as _fit_pptx_image_box
from sandbox_mcp.pptx_templates.images import validate_and_measure_image as _validate_pptx_image
from sandbox_mcp.pptx_templates.package_paths import _rel_path_for as _pptx_rel_path_for
from sandbox_mcp.pptx_templates.package_paths import _rel_target_between as _pptx_rel_target_between
from sandbox_mcp.pptx_templates.part_names import next_numbered_part as _next_pptx_part
from sandbox_mcp.pptx_templates.part_names import next_rel_id as _next_pptx_rel_id
from sandbox_mcp.pptx_templates.part_names import next_shape_id as _next_pptx_shape_id


def _clone_edit_warnings(
    prefix: str, report: dict[str, Any], *, ignored_fields: list[str] | None = None
) -> list[str]:
    warns: list[str] = []
    if report.get("missed_replacements"):
        warns.append(f"{prefix}: replacements matched 0 times: {report['missed_replacements'][:6]}")
    if report.get("missed_shapes"):
        warns.append(f"{prefix}: shape_updates targets not found: {report['missed_shapes'][:6]}")
    if report.get("missed_tables"):
        warns.append(f"{prefix}: table_updates out of range: {report['missed_tables'][:6]}")
    if ignored_fields:
        warns.append(f"{prefix}: ignored non-clone fields ({', '.join(ignored_fields[:8])})")
    return warns


def _add_replacement_picture(
    parts: dict[str, bytes], slide_part: str, root, blip, old_rids: set[str], new_media
) -> str:
    s_rels_path = _pptx_rel_path_for(slide_part)
    s_rels_root = _parse_xml(parts.get(s_rels_path, _PPTX_SLIDE_RELS.encode()))
    new_rid = _next_pptx_rel_id(s_rels_root)
    LET.SubElement(
        s_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": new_rid, "Type": _REL_IMAGE, "Target": _pptx_rel_target_between(slide_part, new_media)},
    )

    blip.set(f"{{{_NS_OREL}}}embed", new_rid)
    parts[slide_part] = _to_xml_bytes(root)

    still_used_on_slide: set[str] = set()
    for el in root.iter():
        for ak, av in el.attrib.items():
            if av in old_rids and "relationships" in _ns_uri(ak).lower():
                still_used_on_slide.add(av)
    removable_rids = old_rids - still_used_on_slide
    candidate_old_media: list[str] = []
    if removable_rids:
        for rel in list(s_rels_root.findall(f"{{{_NS_REL}}}Relationship")):
            if rel.get("Id") in removable_rids:
                if (rel.get("TargetMode") or "").lower() != "external":
                    res = _resolve_ooxml_rel_target(slide_part, (rel.get("Target") or "").split("#", 1)[0])
                    if res and res.startswith("ppt/media/"):
                        candidate_old_media.append(res)
                s_rels_root.remove(rel)
    parts[s_rels_path] = _to_xml_bytes(s_rels_root)

    if candidate_old_media:
        still_ref = _referenced_targets_across_rels(parts, exclude_rels=set())
        for old_m in candidate_old_media:
            if old_m != new_media and old_m not in still_ref:
                parts.pop(old_m, None)

    return new_media


def _replace_slide_picture(
    parts: dict[str, bytes],
    slide_part: str,
    image_bytes: bytes,
    *,
    source_id: str | None = None,
    shape_name: str | None = None,
    image_index: int | None = None,
) -> str:
    """Replace an existing `<p:pic>` blip on `slide_part` cleanly: removes old relationship, prunes unreferenced
    old media, strips SVG vector overrides (`svgBlip`/`imgProps`) & `r:link`, and resets old crop (`a:srcRect`) (M3)."""
    _, _, ext = _validate_pptx_image(image_bytes)
    root = _parse_xml(parts[slide_part])
    pics = root.findall(f".//{{{_NS_P}}}pic")
    if not pics:
        raise ValueError("no picture shape found on slide")
    target_pic = None
    if source_id is not None or shape_name is not None:
        for pic in pics:
            cnv = pic.find(f".//{{{_NS_P}}}cNvPr")
            if cnv is None:
                continue
            if source_id is not None and cnv.get("id") == source_id:
                target_pic = pic
                break
            if shape_name is not None and cnv.get("name") == shape_name:
                target_pic = pic
                break
    else:
        idx = int(image_index or 0)
        if 0 <= idx < len(pics):
            target_pic = pics[idx]
    if target_pic is None:
        raise ValueError("target picture shape not found on slide")

    blip_fill = target_pic.find(f"{{{_NS_P}}}blipFill")
    blip = blip_fill.find(f"{{{_NS_A}}}blip") if blip_fill is not None else None
    if blip is None:
        blip = target_pic.find(f".//{{{_NS_A}}}blip")
    if blip is None:
        raise ValueError("picture shape has no blip element")

    old_rids: set[str] = set()
    for attr_k in (f"{{{_NS_OREL}}}embed", f"{{{_NS_OREL}}}link"):
        old_v = blip.get(attr_k)
        if old_v:
            old_rids.add(old_v)
    if f"{{{_NS_OREL}}}link" in blip.attrib:
        del blip.attrib[f"{{{_NS_OREL}}}link"]

    blip_ext_lst = blip.find(f"{{{_NS_A}}}extLst")
    if blip_ext_lst is not None:
        for ext_el in list(blip_ext_lst):
            drop_ext = False
            for sub in ext_el.iter():
                loc = _local_name(sub.tag)
                if loc in ("svgBlip", "imgProps"):
                    drop_ext = True
                    for ak, av in sub.attrib.items():
                        if "relationships" in _ns_uri(ak).lower() and av:
                            old_rids.add(av)
            if drop_ext:
                blip_ext_lst.remove(ext_el)
        if len(blip_ext_lst) == 0:
            blip.remove(blip_ext_lst)

    if blip_fill is not None:
        for sr in list(blip_fill.findall(f"{{{_NS_A}}}srcRect")):
            blip_fill.remove(sr)

    fext = "jpg" if ext == "jpeg" else "png"
    new_media = _next_pptx_part(parts, "ppt/media/image", f".{fext}")
    parts[new_media] = image_bytes
    _ensure_pptx_media_content_types(parts)

    return _add_replacement_picture(parts, slide_part, root, blip, old_rids, new_media)


def _add_slide_picture(
    parts: dict[str, bytes],
    slide_part: str,
    image_bytes: bytes,
    *,
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    fit: str = "contain",
    name: str = "Picture",
) -> str:
    """Append a validated PNG/JPEG `<p:pic>` onto `slide_part` with aspect-ratio protection."""
    iw, ih, ext = _validate_pptx_image(image_bytes)
    root = _parse_xml(parts[slide_part])
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        raise ValueError("malformed slide XML: missing spTree")

    fext = "jpg" if ext == "jpeg" else "png"
    new_media = _next_pptx_part(parts, "ppt/media/image", f".{fext}")
    parts[new_media] = image_bytes
    _ensure_pptx_media_content_types(parts)

    s_rels_path = _pptx_rel_path_for(slide_part)
    s_rels_root = _parse_xml(parts.get(s_rels_path, _PPTX_SLIDE_RELS.encode()))
    new_rid = _next_pptx_rel_id(s_rels_root)
    LET.SubElement(
        s_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": new_rid, "Type": _REL_IMAGE, "Target": _pptx_rel_target_between(slide_part, new_media)},
    )
    parts[s_rels_path] = _to_xml_bytes(s_rels_root)

    px, py, pw, ph, srect = _fit_pptx_image_box(iw, ih, x_emu, y_emu, w_emu, h_emu, fit=fit)
    crop_xml = f'<a:srcRect l="{srect[0]}" t="{srect[1]}" r="{srect[2]}" b="{srect[3]}"/>' if srect else ""
    sid = _next_pptx_shape_id(root)
    pic_xml = (
        f'<p:pic xmlns:p="{_NS_P}" xmlns:a="{_NS_A}" xmlns:r="{_NS_OREL}">'
        f'<p:nvPicPr><p:cNvPr id="{sid}" name="{_xml_esc_attr(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{new_rid}"/>{crop_xml}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{px}" y="{py}"/><a:ext cx="{pw}" cy="{ph}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        "</p:pic>"
    )
    _insert_into_sp_tree(sp_tree, _parse_xml(pic_xml.encode()))
    parts[slide_part] = _to_xml_bytes(root)
    return new_media
