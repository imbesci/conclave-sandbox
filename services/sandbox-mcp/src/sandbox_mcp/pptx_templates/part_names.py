from __future__ import annotations

import re

from lxml import etree as LET

from sandbox_mcp.pptx_templates.package_paths import _parse_xml, _to_xml_bytes
from sandbox_mcp.pptx_templates.xml_names import _CT_PPTX_MAIN, _NS_CT, _NS_P, _NS_REL, _TEMPLATE_MAIN_CTS


def normalize_template_content_types(parts: dict[str, bytes]) -> None:
    """Convert `.potx` / `.potm` / `.pptm` / `.ppsx` main presentation ContentType to standard `.pptx`."""
    if "[Content_Types].xml" not in parts:
        return
    ct_root = _parse_xml(parts["[Content_Types].xml"])
    changed = False
    for ov in ct_root.findall(f"{{{_NS_CT}}}Override"):
        ct_low = (ov.get("ContentType") or "").lower()
        if ct_low in _TEMPLATE_MAIN_CTS:
            ov.set("ContentType", _CT_PPTX_MAIN)
            changed = True
    if changed:
        parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def ensure_default_content_type(parts: dict[str, bytes], ext: str, content_type: str) -> None:
    if "[Content_Types].xml" not in parts:
        return
    ext_l = ext.lstrip(".").lower()
    ct_root = _parse_xml(parts["[Content_Types].xml"])
    for el in ct_root.findall(f"{{{_NS_CT}}}Default"):
        if (el.get("Extension") or "").lower() == ext_l:
            return
    LET.SubElement(ct_root, f"{{{_NS_CT}}}Default", {"Extension": ext_l, "ContentType": content_type})
    parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def ensure_override_content_type(parts: dict[str, bytes], part_name: str, content_type: str) -> None:
    if "[Content_Types].xml" not in parts:
        return
    pn = part_name if part_name.startswith("/") else f"/{part_name}"
    ct_root = _parse_xml(parts["[Content_Types].xml"])
    for el in ct_root.findall(f"{{{_NS_CT}}}Override"):
        if el.get("PartName") == pn:
            el.set("ContentType", content_type)
            parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)
            return
    LET.SubElement(ct_root, f"{{{_NS_CT}}}Override", {"PartName": pn, "ContentType": content_type})
    parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def next_numbered_part(parts: dict[str, bytes], prefix: str, suffix: str) -> str:
    pat = re.compile(rf"^{re.escape(prefix)}(\d+){re.escape(suffix)}$", re.IGNORECASE)
    used = [int(m.group(1)) for k in parts if (m := pat.fullmatch(k))]
    return f"{prefix}{(max(used, default=0) + 1)}{suffix}"


def next_rel_id(rels_root: LET._Element) -> str:
    used = []
    for rel in rels_root.findall(f"{{{_NS_REL}}}Relationship"):
        rid = rel.get("Id", "")
        if rid.startswith("rId") and rid[3:].isdigit():
            used.append(int(rid[3:]))
    return f"rId{(max(used, default=0) + 1)}"


def next_shape_id(slide_root: LET._Element) -> int:
    used = []
    for cnv in slide_root.findall(f".//{{{_NS_P}}}cNvPr"):
        v = cnv.get("id", "")
        if v.isdigit():
            used.append(int(v))
    return max(used, default=1) + 1
