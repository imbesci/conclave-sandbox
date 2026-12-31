from __future__ import annotations

import posixpath

from sandbox_mcp.office.audit.output_checks import _resolve_ooxml_rel_target_candidates
from sandbox_mcp.office.pptx.text_edits import _referenced_targets_across_rels
from sandbox_mcp.office.sanitizing.relationships import (
    _owner_part_from_rels_path,
    _strip_dangling_rid_elements,
)
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import (
    _NS_CT,
    _NS_OREL,
    _NS_P,
    _NS_REL,
    _REL_NOTES_MASTER,
    _REL_SLIDE_LAYOUT,
    _REL_SLIDE_MASTER,
    _REL_THEME,
)
from sandbox_mcp.pptx_templates.template_parts import _remove_section_lst as _remove_pptx_section_lst


def _rels_targets_of(parts: dict[str, bytes], owned_prefixes_low, part_path: str) -> list[str]:
    r_path = f"{posixpath.dirname(part_path)}/_rels/{posixpath.basename(part_path)}.rels"
    if r_path not in parts:
        return []
    lower_to_key = {k.lower(): k for k in parts}
    out_t: list[str] = []
    for rel in _parse_xml(parts[r_path]).findall(f"{{{_NS_REL}}}Relationship"):
        if (rel.get("TargetMode") or "").lower() == "external":
            continue
        rtype = rel.get("Type", "")
        tgt = (rel.get("Target") or "").split("#", 1)[0]
        if not tgt or rtype in (_REL_SLIDE_LAYOUT, _REL_SLIDE_MASTER, _REL_NOTES_MASTER, _REL_THEME):
            continue
        for cand in _resolve_ooxml_rel_target_candidates(part_path, tgt):
            actual = cand if cand in parts else lower_to_key.get(cand.lower())
            if actual and actual.lower().startswith(owned_prefixes_low):
                if actual not in out_t:
                    out_t.append(actual)
                break
    return out_t


def _prune_orphaned_parts(parts: dict[str, bytes], del_spaths, del_srels) -> None:
    owned_prefixes_low = (
        "ppt/notesslides/",
        "ppt/comments/",
        "ppt/media/",
        "ppt/charts/",
        "ppt/diagrams/",
        "ppt/embeddings/",
    )
    del_spaths_low = {sp.lower() for sp in del_spaths}

    candidates: set[str] = set()
    ct_root = _parse_xml(parts["[Content_Types].xml"]) if "[Content_Types].xml" in parts else None
    removed_ct_names: set[str] = set()
    for spath in del_spaths:
        candidates.update(_rels_targets_of(parts, owned_prefixes_low, spath))
        parts.pop(spath, None)
        removed_ct_names.add(f"/{spath}")
    for sr in del_srels:
        parts.pop(sr, None)

    for rpath in list(parts.keys()):
        if not rpath.endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            rroot = _parse_xml(parts[rpath])
        except Exception:
            continue
        bad_rids: set[str] = set()
        for rel in list(rroot.findall(f"{{{_NS_REL}}}Relationship")):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            cands = _resolve_ooxml_rel_target_candidates(owner, rel.get("Target") or "")
            if any(c in parts for c in cands):
                continue
            if any(c.lower() in del_spaths_low for c in cands):
                rid_val = rel.get("Id")
                if rid_val:
                    bad_rids.add(rid_val)
                rroot.remove(rel)
        if bad_rids:
            parts[rpath] = _to_xml_bytes(rroot)
            if owner in parts and owner.lower().endswith(".xml"):
                cleaned = _strip_dangling_rid_elements(parts[owner], bad_rids)
                if cleaned is not None:
                    parts[owner] = cleaned

    while candidates:
        cand_rels = {f"{posixpath.dirname(c)}/_rels/{posixpath.basename(c)}.rels" for c in candidates}
        still_ref = _referenced_targets_across_rels(parts, exclude_rels=cand_rels)
        surviving = [c for c in candidates if c in still_ref and c in parts]
        for sc in surviving:
            still_ref.update(_rels_targets_of(parts, owned_prefixes_low, sc))
        next_cands: set[str] = set()
        pruned_any = False
        for cand in list(candidates):
            if cand not in parts or cand in still_ref:
                continue
            next_cands.update(_rels_targets_of(parts, owned_prefixes_low, cand))
            parts.pop(cand, None)
            parts.pop(f"{posixpath.dirname(cand)}/_rels/{posixpath.basename(cand)}.rels", None)
            removed_ct_names.add(f"/{cand}")
            pruned_any = True
        if not pruned_any:
            break
        candidates = next_cands

    if ct_root is not None and removed_ct_names:
        ct_changed = False
        for ov in list(ct_root.findall(f"{{{_NS_CT}}}Override")):
            if ov.get("PartName") in removed_ct_names:
                ct_root.remove(ov)
                ct_changed = True
        if ct_changed:
            parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def _remove_slides_and_prune(parts: dict[str, bytes], entries: list[tuple[str, str, str]]) -> None:
    """Batch-remove one or more slides from `presentation.xml` + `.rels`, scrub `<p:custShowLst>`,
    `<p14:sectionLst>`, and cross-slide links targeting removed slides (H2), and prune orphaned parts in O(N)."""
    if not entries:
        return
    del_sids = {sid for sid, _, _ in entries}
    del_rids = {rid for _, rid, _ in entries}
    del_spaths = {spath for _, _, spath in entries}
    del_srels = {f"ppt/slides/_rels/{posixpath.basename(sp)}.rels" for sp in del_spaths}

    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_lst is not None:
        for el in list(sld_lst.findall(f"{{{_NS_P}}}sldId")):
            if el.get("id") in del_sids:
                sld_lst.remove(el)
    cust_lst = pres_root.find(f"{{{_NS_P}}}custShowLst")
    if cust_lst is not None:
        for cs in list(cust_lst.findall(f"{{{_NS_P}}}custShow")):
            cs_sld_lst = cs.find(f"{{{_NS_P}}}sldLst")
            if cs_sld_lst is not None:
                for cs_sld in list(cs_sld_lst.findall(f"{{{_NS_P}}}sld")):
                    if cs_sld.get(f"{{{_NS_OREL}}}id") in del_rids:
                        cs_sld_lst.remove(cs_sld)
                if len(cs_sld_lst) == 0:
                    cust_lst.remove(cs)
        if len(cust_lst) == 0:
            pres_root.remove(cust_lst)
    _remove_pptx_section_lst(pres_root)
    parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)

    rels_root = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    for rel in list(rels_root.findall(f"{{{_NS_REL}}}Relationship")):
        if rel.get("Id") in del_rids:
            rels_root.remove(rel)
    parts["ppt/_rels/presentation.xml.rels"] = _to_xml_bytes(rels_root)

    _prune_orphaned_parts(parts, del_spaths, del_srels)


def _remove_slide_and_prune(parts: dict[str, bytes], sid: str, rid: str, spath: str) -> None:
    """Remove a single slide from `presentation.xml` + `.rels` and prune orphaned parts (H2, M2)."""
    _remove_slides_and_prune(parts, [(sid, rid, spath)])
