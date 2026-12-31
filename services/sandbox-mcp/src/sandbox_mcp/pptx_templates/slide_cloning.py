from __future__ import annotations

import re

from lxml import etree as LET

from sandbox_mcp.pptx_templates.package_paths import (
    _parse_xml,
    _rel_path_for,
    _rel_target_between,
    _resolve_part_key,
    _resolve_target,
    _to_xml_bytes,
)
from sandbox_mcp.pptx_templates.part_names import (
    ensure_override_content_type,
    next_numbered_part,
    next_rel_id,
)
from sandbox_mcp.pptx_templates.template_parts import _remove_section_lst
from sandbox_mcp.pptx_templates.xml_names import (
    _CT_CHART,
    _CT_NOTES_SLIDE,
    _CT_SLIDE,
    _NS_CT,
    _NS_OREL,
    _NS_P,
    _NS_REL,
    _REL_CHART,
    _REL_COMMENTS,
    _REL_NOTES_SLIDE,
    _REL_SLIDE,
    _REL_SLIDE_LAYOUT,
)


def _clone_part_tree(
    parts: dict[str, bytes],
    src_part: str,
    prefix: str,
    suffix: str,
    override_ct: str | None = None,
) -> str:
    """Clone a slide-owned sub-part (such as a chart XML and its colors/styles) to fresh part names."""
    dst_part = next_numbered_part(parts, prefix, suffix)
    parts[dst_part] = parts[src_part]
    if override_ct:
        ensure_override_content_type(parts, dst_part, override_ct)
    src_rels_path = _rel_path_for(src_part)
    if src_rels_path in parts:
        src_rroot = _parse_xml(parts[src_rels_path])
        dst_rroot = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
        for rel in src_rroot.findall(f"{{{_NS_REL}}}Relationship"):
            tmode = (rel.get("TargetMode") or "").lower()
            tgt = rel.get("Target", "")
            rtype = rel.get("Type", "")
            rid = rel.get("Id", "")
            if tmode == "external":
                LET.SubElement(
                    dst_rroot,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": tgt, "TargetMode": "External"},
                )
                continue
            resolved = _resolve_target(src_part, tgt)
            if not resolved or resolved not in parts:
                continue
            if resolved.startswith("ppt/charts/") and resolved.endswith(".xml"):
                base_stem = re.sub(r"\d+\.xml$", "", resolved)
                sub_ct = None
                if "[Content_Types].xml" in parts:
                    for ov in _parse_xml(parts["[Content_Types].xml"]).findall(f"{{{_NS_CT}}}Override"):
                        if ov.get("PartName") == f"/{resolved}":
                            sub_ct = ov.get("ContentType")
                            break
                cloned_sub = next_numbered_part(parts, base_stem, ".xml")
                parts[cloned_sub] = parts[resolved]
                if sub_ct:
                    ensure_override_content_type(parts, cloned_sub, sub_ct)
                new_tgt = _rel_target_between(dst_part, cloned_sub)
            else:
                new_tgt = _rel_target_between(dst_part, resolved)
            LET.SubElement(
                dst_rroot,
                f"{{{_NS_REL}}}Relationship",
                {"Id": rid, "Type": rtype, "Target": new_tgt},
            )
        parts[_rel_path_for(dst_part)] = _to_xml_bytes(dst_rroot)
    return dst_part


def _copy_rels_and_targets(
    parts: dict[str, bytes],
    source_slide_part: str,
    copy_notes: bool,
    preserve_slide_links: bool,
    new_slide_part,
) -> set[str]:
    src_rels_path = _rel_path_for(source_slide_part)
    new_rels_root = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
    dropped_rids: set[str] = set()
    if src_rels_path in parts:
        src_rroot = _parse_xml(parts[src_rels_path])
        for rel in src_rroot.findall(f"{{{_NS_REL}}}Relationship"):
            rid = rel.get("Id", "")
            rtype = rel.get("Type", "")
            tgt = rel.get("Target", "")
            tmode = (rel.get("TargetMode") or "").lower()
            if not rid or not rtype or not tgt:
                continue
            if rtype == _REL_COMMENTS or rtype.lower().endswith("/comments"):
                dropped_rids.add(rid)
                continue
            if (rtype == _REL_SLIDE or rtype.lower().endswith("/slide")) and not preserve_slide_links:
                dropped_rids.add(rid)
                continue
            if tmode == "external":
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": tgt, "TargetMode": "External"},
                )
                continue
            resolved = _resolve_part_key(parts, source_slide_part, tgt)
            if not resolved:
                dropped_rids.add(rid)
                continue
            if rtype == _REL_NOTES_SLIDE:
                if not copy_notes:
                    dropped_rids.add(rid)
                    continue
                new_notes = next_numbered_part(parts, "ppt/notesSlides/notesSlide", ".xml")
                parts[new_notes] = parts[resolved]
                ensure_override_content_type(parts, new_notes, _CT_NOTES_SLIDE)
                old_nr_path = _rel_path_for(resolved)
                n_rels = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
                if old_nr_path in parts:
                    for nrel in _parse_xml(parts[old_nr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                        n_rid = nrel.get("Id", "")
                        n_type = nrel.get("Type", "")
                        n_tgt = nrel.get("Target", "")
                        if n_type == _REL_SLIDE:
                            n_tgt = _rel_target_between(new_notes, new_slide_part)
                        elif (nrel.get("TargetMode") or "").lower() != "external":
                            n_res = _resolve_target(resolved, n_tgt)
                            if n_res:
                                n_tgt = _rel_target_between(new_notes, n_res)
                        attrs = {"Id": n_rid, "Type": n_type, "Target": n_tgt}
                        if (nrel.get("TargetMode") or "").lower() == "external":
                            attrs["TargetMode"] = "External"
                        LET.SubElement(n_rels, f"{{{_NS_REL}}}Relationship", attrs)
                else:
                    LET.SubElement(
                        n_rels,
                        f"{{{_NS_REL}}}Relationship",
                        {
                            "Id": "rId1",
                            "Type": _REL_SLIDE,
                            "Target": _rel_target_between(new_notes, new_slide_part),
                        },
                    )
                parts[_rel_path_for(new_notes)] = _to_xml_bytes(n_rels)
                new_tgt = _rel_target_between(new_slide_part, new_notes)
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": new_tgt},
                )
            elif rtype == _REL_CHART:
                cloned_chart = _clone_part_tree(parts, resolved, "ppt/charts/chart", ".xml", _CT_CHART)
                new_tgt = _rel_target_between(new_slide_part, cloned_chart)
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": new_tgt},
                )
            else:
                new_tgt = _rel_target_between(new_slide_part, resolved)
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": new_tgt},
                )
    parts[_rel_path_for(new_slide_part)] = _to_xml_bytes(new_rels_root)
    return dropped_rids


def _copy_slide_relationships(
    parts: dict[str, bytes],
    source_slide_part: str,
    copy_notes: bool,
    preserve_slide_links: bool,
    new_slide_part,
) -> None:
    dropped_rids = _copy_rels_and_targets(
        parts, source_slide_part, copy_notes, preserve_slide_links, new_slide_part
    )
    if dropped_rids:
        s_root = _parse_xml(parts[new_slide_part])
        s_changed = False
        for el in list(s_root.iter()):
            if any(av in dropped_rids and "relationships" in ak.lower() for ak, av in el.attrib.items()):
                par = el.getparent()
                if par is not None:
                    par.remove(el)
                    s_changed = True
        if s_changed:
            parts[new_slide_part] = _to_xml_bytes(s_root)


def clone_pptx_slide(
    parts: dict[str, bytes],
    source_slide_part: str,
    *,
    insert_at: int | None = None,
    copy_notes: bool = True,
    preserve_slide_links: bool = False,
) -> tuple[str, str]:
    """Deeply clone `source_slide_part` into a new slide part registered in `presentation.xml`.

    - Shares immutable slideLayout, media, and safe external hyperlinks cleanly.
    - Clones `notesSlide` (if `copy_notes=True`) and `chart` parts into unique targets so slides never collide.
    - Drops internal `.../slide` links during template-backed creation (`preserve_slide_links=False`, H2) where
      sample slides are pruned, and preserves valid targets during in-place `duplicate_slide` (L4).
    - Never duplicates `comments` relationships across slides.
    Returns `(new_slide_part, new_presentation_rid)`.
    """
    if source_slide_part not in parts:
        raise ValueError(f"source slide part not found: {source_slide_part}")
    new_slide_part = next_numbered_part(parts, "ppt/slides/slide", ".xml")
    parts[new_slide_part] = parts[source_slide_part]
    ensure_override_content_type(parts, new_slide_part, _CT_SLIDE)

    _copy_slide_relationships(parts, source_slide_part, copy_notes, preserve_slide_links, new_slide_part)

    pres_rels_root = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    new_rid = next_rel_id(pres_rels_root)
    LET.SubElement(
        pres_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {
            "Id": new_rid,
            "Type": _REL_SLIDE,
            "Target": _rel_target_between("ppt/presentation.xml", new_slide_part),
        },
    )
    parts["ppt/_rels/presentation.xml.rels"] = _to_xml_bytes(pres_rels_root)

    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_lst is None:
        sld_lst = LET.Element(f"{{{_NS_P}}}sldIdLst")
        sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
        if sld_sz is not None:
            pres_root.insert(pres_root.index(sld_sz), sld_lst)
        else:
            pres_root.append(sld_lst)
    existing_sids = [
        int(el.get("id", "0"))
        for el in sld_lst.findall(f"{{{_NS_P}}}sldId")
        if str(el.get("id", "")).isdigit()
    ]
    next_sid = max(existing_sids, default=255) + 1
    new_sid_el = LET.Element(f"{{{_NS_P}}}sldId", {"id": str(next_sid), f"{{{_NS_OREL}}}id": new_rid})
    if insert_at is not None:
        sld_lst.insert(max(0, min(int(insert_at), len(sld_lst))), new_sid_el)
    else:
        sld_lst.append(new_sid_el)
    _remove_section_lst(pres_root)
    parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
    return new_slide_part, new_rid


def register_new_slide(
    parts: dict[str, bytes],
    slide_xml: bytes,
    *,
    layout_part: str,
    extra_rels: list[tuple[str, str, str]] | None = None,
    insert_at: int | None = None,
) -> tuple[str, str]:
    """Add a newly rendered slide XML into `parts`, wired to `layout_part` and `extra_rels` (`(rid, rtype, target_part)`)."""
    new_slide_part = next_numbered_part(parts, "ppt/slides/slide", ".xml")
    parts[new_slide_part] = slide_xml
    ensure_override_content_type(parts, new_slide_part, _CT_SLIDE)

    rels_root = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
    LET.SubElement(
        rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": "rId1", "Type": _REL_SLIDE_LAYOUT, "Target": _rel_target_between(new_slide_part, layout_part)},
    )
    for rid, rtype, target_part in extra_rels or []:
        tgt = (
            target_part if target_part.startswith("../") else _rel_target_between(new_slide_part, target_part)
        )
        LET.SubElement(rels_root, f"{{{_NS_REL}}}Relationship", {"Id": rid, "Type": rtype, "Target": tgt})
    parts[_rel_path_for(new_slide_part)] = _to_xml_bytes(rels_root)

    pres_rels_root = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    new_rid = next_rel_id(pres_rels_root)
    LET.SubElement(
        pres_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {
            "Id": new_rid,
            "Type": _REL_SLIDE,
            "Target": _rel_target_between("ppt/presentation.xml", new_slide_part),
        },
    )
    parts["ppt/_rels/presentation.xml.rels"] = _to_xml_bytes(pres_rels_root)

    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_lst is None:
        sld_lst = LET.Element(f"{{{_NS_P}}}sldIdLst")
        sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
        if sld_sz is not None:
            pres_root.insert(pres_root.index(sld_sz), sld_lst)
        else:
            pres_root.append(sld_lst)
    existing_sids = [
        int(el.get("id", "0"))
        for el in sld_lst.findall(f"{{{_NS_P}}}sldId")
        if str(el.get("id", "")).isdigit()
    ]
    next_sid = max(existing_sids, default=255) + 1
    new_sid_el = LET.Element(f"{{{_NS_P}}}sldId", {"id": str(next_sid), f"{{{_NS_OREL}}}id": new_rid})
    if insert_at is not None:
        sld_lst.insert(max(0, min(int(insert_at), len(sld_lst))), new_sid_el)
    else:
        sld_lst.append(new_sid_el)
    _remove_section_lst(pres_root)
    parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
    return new_slide_part, new_rid
