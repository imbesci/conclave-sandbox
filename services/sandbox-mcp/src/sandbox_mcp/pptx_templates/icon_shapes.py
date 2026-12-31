from __future__ import annotations

import posixpath
import re

from lxml import etree as LET

from sandbox_mcp.pptx_templates.icon_rules import (
    _DISALLOWED_ICON_LOCAL_TAGS,
    _GENERIC_SHAPE_NAME_RE,
    _ICON_CTRL_RE,
    _ICON_STOPWORDS,
    _ICON_WS_RE,
    _SAFE_ICON_MEDIA_EXTS,
)
from sandbox_mcp.pptx_templates.package_paths import _resolve_part_key
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_OREL, _NS_P, MAX_IMAGE_BYTES


def _clean_icon_text(raw: str | None, max_len: int) -> str:
    if not raw:
        return ""
    s = _ICON_CTRL_RE.sub("", str(raw))
    s = _ICON_WS_RE.sub(" ", s)
    s = re.sub(r" {2,}", " ", s).strip()
    return s[:max_len]


def _slugify_icon(raw: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", raw.lower()).strip("_")
    return s[:48] or "corp_icon"


def _icon_tokens(raw: str) -> list[str]:
    toks = [t for t in re.findall(r"[a-z0-9]+", raw.lower()) if len(t) >= 2 and t not in _ICON_STOPWORDS]
    return list(dict.fromkeys(toks))


def _is_meaningful_name(name: str) -> bool:
    n = _clean_icon_text(name, 80)
    if len(n) < 2:
        return False
    return _GENERIC_SHAPE_NAME_RE.fullmatch(n) is None


def _el_cnvpr(el: LET._Element) -> LET._Element | None:
    tag = el.tag.rsplit("}", 1)[-1]
    if tag == "sp":
        return el.find(f"{{{_NS_P}}}nvSpPr/{{{_NS_P}}}cNvPr")
    if tag == "grpSp":
        return el.find(f"{{{_NS_P}}}nvGrpSpPr/{{{_NS_P}}}cNvPr")
    if tag == "pic":
        return el.find(f"{{{_NS_P}}}nvPicPr/{{{_NS_P}}}cNvPr")
    return None


def _el_xfrm_box(el: LET._Element) -> tuple[int, int, int, int] | None:
    tag = el.tag.rsplit("}", 1)[-1]
    pr = el.find(f"{{{_NS_P}}}grpSpPr") if tag == "grpSp" else el.find(f"{{{_NS_P}}}spPr")
    if pr is None:
        return None
    xfrm = pr.find(f"{{{_NS_A}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return None
    try:
        x = int(off.get("x", "0"))
        y = int(off.get("y", "0"))
        cx = int(ext.get("cx", "0"))
        cy = int(ext.get("cy", "0"))
    except (TypeError, ValueError):
        return None
    if cx <= 0 or cy <= 0:
        return None
    return (x, y, cx, cy)


def _el_plain_text(el: LET._Element) -> str:
    pieces = [(t.text or "") for t in el.findall(f".//{{{_NS_A}}}t") if t.text]
    return _clean_icon_text(" ".join(pieces), 120)


def _el_has_placeholder(el: LET._Element) -> bool:
    return el.find(f".//{{{_NS_P}}}ph") is not None


def _el_has_disallowed_icon_xml(el: LET._Element) -> bool:
    """Reject icon elements containing mc:AlternateContent, graphicFrame/chart, OLE, media, or ActiveX controls (M5)."""
    for node in el.iter():
        if not isinstance(node.tag, str):
            continue
        if node.tag.rsplit("}", 1)[-1] in _DISALLOWED_ICON_LOCAL_TAGS:
            return True
    return False


def _el_icon_media_safe(
    el: LET._Element,
    parts: dict[str, bytes],
    slide_part: str,
    src_rels: dict[str, tuple[str, str, str]],
) -> bool:
    """Validate at harvest time that every picture/blip inside an icon resolves to a safe, bounded media part (M6)."""
    r_embed_attr = f"{{{_NS_OREL}}}embed"
    r_link_attr = f"{{{_NS_OREL}}}link"
    pic_nodes = [el] if el.tag.rsplit("}", 1)[-1] == "pic" else list(el.findall(f".//{{{_NS_P}}}pic"))
    for pnode in pic_nodes:
        bf = pnode.find(f"{{{_NS_P}}}blipFill")
        blip = bf.find(f"{{{_NS_A}}}blip") if bf is not None else None
        if (
            blip is None
            or not (blip.get(r_embed_attr) or "").strip()
            or (blip.get(r_link_attr) or "").strip()
        ):
            return False
    for node in el.iter():
        if not isinstance(node.tag, str):
            continue
        local = node.tag.rsplit("}", 1)[-1]
        if local not in ("blip", "svgBlip"):
            continue
        if (node.get(r_link_attr) or "").strip():
            return False
        rid = (node.get(r_embed_attr) or "").strip()
        if not rid:
            return False
        rel_info = src_rels.get(rid)
        if not rel_info or rel_info[2] == "external":
            return False
        src_media = _resolve_media_part_case_insensitive(parts, slide_part, rel_info[1])
        if not src_media or src_media not in parts:
            return False
        ext = posixpath.splitext(src_media)[1].lower()
        if ext not in _SAFE_ICON_MEDIA_EXTS:
            return False
        mbytes = parts[src_media]
        if not mbytes or len(mbytes) > MAX_IMAGE_BYTES:
            return False
    return True


def _resolve_media_part_case_insensitive(parts: dict[str, bytes], owner_part: str, target: str) -> str | None:
    resolved = _resolve_part_key(parts, owner_part, target)
    if resolved and resolved in parts:
        return resolved
    lower_map = {k.lower(): k for k in parts}
    cand_raw = posixpath.normpath(
        posixpath.join(posixpath.dirname(owner_part), target.split("#", 1)[0])
    ).lstrip("/")
    if cand_raw in parts:
        return cand_raw
    return lower_map.get(cand_raw.lower())
