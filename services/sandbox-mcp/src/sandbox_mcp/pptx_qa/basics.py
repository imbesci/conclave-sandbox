from __future__ import annotations

import re
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_templates.package_paths import _parse_xml, _resolve_part_key
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_OREL, _NS_P, _NS_REL

_STD_SLIDE_W = 12_192_000


_STD_SLIDE_H = 6_858_000


_MAX_SHAPES_PER_SLIDE = 400


_MAX_PAIRWISE_BOXES = 160


_MAX_AUDITED_SLIDES = 80


_WS_RE = re.compile(r"\s+")


def _local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _safe_int(val: str | int | None, default: int = 0) -> int:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, int):
        return val if -(10**12) <= val <= 10**12 else default
    try:
        s = val.strip()
        if not s or len(s) > 18:
            return default
        v = int(s)
        return v if -(10**12) <= v <= 10**12 else default
    except (ValueError, TypeError, AttributeError):
        return default


def _is_opaque_solid_fill(sp_pr: LET._Element | None) -> bool:
    """Return False if a solidFill specifies low alpha (<75% opacity) so translucent panels never hide real collisions."""
    if sp_pr is None:
        return False
    sf = sp_pr.find(f"{{{_NS_A}}}solidFill")
    if sf is None:
        return False
    for alpha_el in sf.findall(f".//{{{_NS_A}}}alpha"):
        av = _safe_int(alpha_el.get("val"), 100_000)
        if av < 75_000:
            return False
    return True


def _norm_txt(s: str) -> str:
    return _WS_RE.sub(" ", s).strip().lower()


def _ordered_slide_parts(parts: dict[str, bytes]) -> list[str]:
    if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
        return []
    try:
        pres = _parse_xml(parts["ppt/presentation.xml"])
        rels = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    except Exception:
        return []
    rid_map = {rel.get("Id", ""): rel.get("Target", "") for rel in rels.findall(f"{{{_NS_REL}}}Relationship")}
    out: list[str] = []
    for sld_id in pres.findall(f".//{{{_NS_P}}}sldIdLst/{{{_NS_P}}}sldId"):
        rid = sld_id.get(f"{{{_NS_OREL}}}id", "")
        tgt = rid_map.get(rid, "")
        if not tgt:
            continue
        sp = _resolve_part_key(parts, "ppt/presentation.xml", tgt)
        if sp:
            out.append(sp)
    return out
