from __future__ import annotations

import posixpath
from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes


def _owner_part_from_rels_path(rpath: str) -> str | None:
    if rpath == "_rels/.rels":
        return None
    if "/_rels/" not in rpath or not rpath.endswith(".rels"):
        return None
    base_dir, fname = rpath.split("/_rels/", 1)
    owner_name = fname[: -len(".rels")]
    return posixpath.normpath(posixpath.join(base_dir, owner_name))


def _strip_dangling_rid_elements(xml_bytes: bytes, removed_rids: set[str]) -> bytes | None:
    """Remove XML elements referencing stripped dangerous relationship IDs across Transitional & ISO-Strict `r:`
    namespaces so Office never sees dangling `r:id` (N5, 2a)."""
    try:
        root = _parse_xml(xml_bytes)
    except Exception:
        return None
    changed = False
    removable_wrapper_locals = {
        "OLEObject",
        "object",
        "oleObj",
        "externalData",
        "control",
        "attachedTemplate",
        "subDoc",
        "AlternateContent",
    }

    def _has_bad_rid(el: LET._Element) -> bool:
        for ak, av in el.attrib.items():
            if av not in removed_rids:
                continue
            loc_a = _local_name(ak)
            if "relationships" in _ns_uri(ak).lower() or loc_a == "relid":
                return True
        return False

    for el in list(root.iter()):
        if not _has_bad_rid(el):
            continue
        target = el
        parent = target.getparent()
        while parent is not None:
            local = _local_name(parent.tag)
            if local in ("object", "oleObj", "control"):
                target = parent
                parent = target.getparent()
                continue
            break
        if target.getparent() is not None:
            t_local = _local_name(target.tag)
            if t_local in removable_wrapper_locals or _has_bad_rid(target):
                target.getparent().remove(target)
                changed = True
    return _to_xml_bytes(root) if changed else None


def _local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _ns_uri(tag: Any) -> str:
    if not isinstance(tag, str) or not tag.startswith("{"):
        return ""
    return tag[1:].split("}", 1)[0]
