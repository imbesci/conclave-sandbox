from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.audit.content_types import _resolve_ooxml_rel_target
from sandbox_mcp.office.audit.output_checks import _resolve_ooxml_rel_target_candidates
from sandbox_mcp.office.sanitizing.relationships import _owner_part_from_rels_path
from sandbox_mcp.office.xml_basics import _parse_xml, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_A, _NS_OREL, _NS_P, _NS_REL


def _pptx_ordered_slide_parts(parts: dict[str, bytes]) -> list[tuple[str, str, str]]:
    for needed in ("ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"):
        if needed not in parts:
            raise ValueError(f"malformed .pptx: {needed} is missing")
    pres = _parse_xml(parts["ppt/presentation.xml"])
    rels = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    rid_to_target = {
        rel.get("Id", ""): rel.get("Target", "") for rel in rels.findall(f"{{{_NS_REL}}}Relationship")
    }
    ordered: list[tuple[str, str, str]] = []
    for sld_id in pres.findall(f".//{{{_NS_P}}}sldIdLst/{{{_NS_P}}}sldId"):
        sid = sld_id.get("id", "")
        rid = sld_id.get(f"{{{_NS_OREL}}}id", "")
        if rid not in rid_to_target:
            raise ValueError(
                f"malformed .pptx: ppt/_rels/presentation.xml.rels has no relationship {rid!r} for slide {sid}"
            )
        part = _resolve_ooxml_rel_target("ppt/presentation.xml", rid_to_target[rid])
        if part not in parts:
            raise ValueError(f"malformed .pptx: slide part {rid_to_target[rid]!r} is missing from the file")
        ordered.append((sid, rid, part))
    return ordered


def _splice_pptx_paragraph_replace(p_el: LET._Element, find_s: str, repl_s: str) -> int:
    """Run-level replacement in DrawingML `<a:p>` preserving hyperlinks (`a:hlinkClick`), fields, breaks & styling (H6)."""
    replacements = 0
    search_from = 0
    while True:
        segs: list[tuple[int, int, LET._Element, str]] = []
        pos = 0
        for ch in p_el:
            if ch.tag != f"{{{_NS_A}}}r":
                continue
            rpr = ch.find(f"{{{_NS_A}}}rPr")
            if rpr is not None and rpr.find(f"{{{_NS_A}}}hlinkClick") is not None:
                continue
            t_el = ch.find(f"{{{_NS_A}}}t")
            if t_el is None:
                continue
            txt = t_el.text or ""
            segs.append((pos, pos + len(txt), t_el, txt))
            pos += len(txt)
        if not segs:
            break
        full = "".join(s[3] for s in segs)
        hit = full.find(find_s, search_from)
        if hit < 0:
            break
        hit_end = hit + len(find_s)
        first_applied = False
        for s_start, s_end, t_el, txt in segs:
            if s_end <= hit or s_start >= hit_end:
                continue
            local_start = max(0, hit - s_start)
            local_end = min(len(txt), hit_end - s_start)
            if not first_applied:
                t_el.text = txt[:local_start] + repl_s + txt[local_end:]
                first_applied = True
            else:
                t_el.text = txt[:local_start] + txt[local_end:]
        search_from = hit + len(repl_s)
        replacements += 1
        if find_s == repl_s or replacements > 1_000:
            break
    return replacements


def _pptx_replace_txbody(txbody: LET._Element, paragraphs: list[str]) -> None:
    body_pr = txbody.find(f"{{{_NS_A}}}bodyPr")
    lst_style = txbody.find(f"{{{_NS_A}}}lstStyle")
    first_rpr = txbody.find(f".//{{{_NS_A}}}r/{{{_NS_A}}}rPr")
    for child in list(txbody):
        if child not in (body_pr, lst_style):
            txbody.remove(child)
    if body_pr is None:
        txbody.insert(0, LET.Element(f"{{{_NS_A}}}bodyPr"))
    if lst_style is None:
        txbody.insert(1, LET.Element(f"{{{_NS_A}}}lstStyle"))
    for text in paragraphs or [""]:
        p = LET.SubElement(txbody, f"{{{_NS_A}}}p")
        r = LET.SubElement(p, f"{{{_NS_A}}}r")
        if first_rpr is not None:
            r.append(LET.fromstring(LET.tostring(first_rpr)))
        t = LET.SubElement(r, f"{{{_NS_A}}}t")
        t.text = strip_xml_ctrl(text)


def _referenced_targets_across_rels(parts: dict[str, bytes], exclude_rels: set[str]) -> set[str]:
    refs: set[str] = set()
    lower_to_key = {k.lower(): k for k in parts}
    for rpath, rbytes in parts.items():
        if not rpath.endswith(".rels") or rpath in exclude_rels:
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            root = _parse_xml(rbytes)
        except Exception:
            continue
        for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            for cand in _resolve_ooxml_rel_target_candidates(owner, rel.get("Target", "")):
                if cand in parts:
                    refs.add(cand)
                elif cand.lower() in lower_to_key:
                    refs.add(lower_to_key[cand.lower()])
    return refs


def _extract_op_image_bytes(op_spec: dict[str, Any], op_name: str, *, required: bool = False) -> bytes | None:
    """Validate optional/required image payload on a PPTX mutation op cleanly (L2: never raw TypeError)."""
    raw_img = op_spec.get("image_bytes")
    if raw_img is not None:
        if not isinstance(raw_img, (bytes, bytearray)):
            raise ValueError(f"{op_name} image_bytes must be raw bytes")
        return bytes(raw_img)
    if "image_b64" in op_spec and op_spec["image_b64"] is not None:
        if not isinstance(op_spec["image_b64"], str):
            raise ValueError(f"{op_name} image_b64 must be a base64 string")
        import base64

        try:
            return base64.b64decode(op_spec["image_b64"], validate=True)
        except Exception as exc:
            raise ValueError(f"{op_name} invalid base64 image payload") from exc
    if required:
        raise ValueError(f"{op_name} requires image_bytes or image_b64 (resolved from path or artifact_id)")
    return None
