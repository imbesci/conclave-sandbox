from __future__ import annotations

import re
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_templates.icon_cloning import _rel_map_for_slide
from sandbox_mcp.pptx_templates.icon_rules import (
    _ICON_MAX_EMU,
    _ICON_MIN_EMU,
    _ICON_SHEET_KEYWORDS,
    _MAX_HARVESTED_ICONS,
    _TRIVIAL_PRST_GEOMS,
)
from sandbox_mcp.pptx_templates.icon_shapes import (
    _clean_icon_text,
    _el_cnvpr,
    _el_has_disallowed_icon_xml,
    _el_has_placeholder,
    _el_icon_media_safe,
    _el_plain_text,
    _el_xfrm_box,
    _icon_tokens,
    _is_meaningful_name,
    _slugify_icon,
)
from sandbox_mcp.pptx_templates.layouts import HarvestedIcon
from sandbox_mcp.pptx_templates.package_paths import _parse_xml
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_ASVG, _NS_OREL, _NS_P


def _extract_slide_heading(sroot: LET._Element) -> str:
    sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return ""
    for sp in sp_tree.findall(f"{{{_NS_P}}}sp"):
        ph = sp.find(f"{{{_NS_P}}}nvSpPr/{{{_NS_P}}}nvPr/{{{_NS_P}}}ph")
        if ph is not None and (ph.get("type") or "").lower() in ("title", "ctrtitle"):
            txt = _el_plain_text(sp)
            if txt:
                return txt[:64]
    best: tuple[int, str] | None = None
    for sp in sp_tree.findall(f"{{{_NS_P}}}sp"):
        txt = _el_plain_text(sp)
        if not txt or len(txt) < 2:
            continue
        box = _el_xfrm_box(sp)
        y = box[1] if box else 9_999_999
        if best is None or y < best[0]:
            best = (y, txt[:64])
    return best[1] if best else ""


def _collect_icon_candidates(
    parts: dict[str, bytes],
    slide_w: int,
    max_w,
    max_h,
    spath,
    sp_tree,
    slide_rels,
    candidates: list[dict[str, Any]],
    captions: list[tuple[int, int, int, int, str]],
) -> None:
    for child_ord, child in enumerate(sp_tree):
        tag = child.tag.rsplit("}", 1)[-1]
        if tag not in ("sp", "grpSp", "pic"):
            continue
        if _el_has_placeholder(child):
            continue
        box = _el_xfrm_box(child)
        if box is None:
            continue
        x, y, cx, cy = box
        cnv = _el_cnvpr(child)
        if cnv is None:
            continue
        sid = (cnv.get("id") or "").strip()
        if not sid:
            continue

        if tag == "sp":
            txt = _el_plain_text(child)
            sp_pr = child.find(f"{{{_NS_P}}}spPr")
            has_cust = sp_pr is not None and sp_pr.find(f"{{{_NS_A}}}custGeom") is not None
            prst_el = sp_pr.find(f"{{{_NS_A}}}prstGeom") if sp_pr is not None else None
            prst = (prst_el.get("prst") or "") if prst_el is not None else ""
            if txt and not has_cust and (not prst or prst in _TRIVIAL_PRST_GEOMS):
                if 2 <= len(txt) <= 64 and cy <= 680_000 and cx <= int(slide_w * 0.35):
                    captions.append((x, y, cx, cy, txt))
                continue

        if not (_ICON_MIN_EMU <= cx <= max_w and _ICON_MIN_EMU <= cy <= max_h):
            continue
        aspect = cx / float(cy)
        if not (0.35 <= aspect <= 2.85):
            continue

        if _el_has_disallowed_icon_xml(child):
            continue
        if not _el_icon_media_safe(child, parts, spath, slide_rels):
            continue

        descr = _clean_icon_text(cnv.get("descr"), 200)
        title_attr = _clean_icon_text(cnv.get("title"), 80)
        raw_name = _clean_icon_text(cnv.get("name"), 80)
        meaningful_name = raw_name if _is_meaningful_name(raw_name) else ""

        kind: str | None = None
        if tag == "pic":
            bf = child.find(f"{{{_NS_P}}}blipFill")
            blip = bf.find(f"{{{_NS_A}}}blip") if bf is not None else None
            if blip is None or not (blip.get(f"{{{_NS_OREL}}}embed") or "").strip():
                continue
            has_svg = blip.find(f".//{{{_NS_ASVG}}}svgBlip") is not None
            kind = "svg_picture" if has_svg else "raster_picture"
        elif tag == "grpSp":
            has_visual = (
                child.find(f".//{{{_NS_A}}}custGeom") is not None
                or child.find(f".//{{{_NS_A}}}prstGeom") is not None
                or child.find(f".//{{{_NS_P}}}pic") is not None
            )
            if not has_visual:
                continue
            kind = "vector_group"
            if not descr and not title_attr and not meaningful_name:
                for sub_cnv in child.findall(f".//{{{_NS_P}}}cNvPr"):
                    if sub_cnv is cnv:
                        continue
                    sd = _clean_icon_text(sub_cnv.get("descr"), 200)
                    st = _clean_icon_text(sub_cnv.get("title"), 80)
                    sn = _clean_icon_text(sub_cnv.get("name"), 80)
                    if sd and not descr:
                        descr = sd
                    if st and not title_attr:
                        title_attr = st
                    if _is_meaningful_name(sn) and not meaningful_name:
                        meaningful_name = sn
                    if descr or title_attr:
                        break
            grp_txt = _el_plain_text(child)
            if grp_txt and 2 <= len(grp_txt) <= 48 and not title_attr and not meaningful_name:
                meaningful_name = grp_txt
        else:
            sp_pr = child.find(f"{{{_NS_P}}}spPr")
            has_cust = sp_pr is not None and sp_pr.find(f"{{{_NS_A}}}custGeom") is not None
            prst_el = sp_pr.find(f"{{{_NS_A}}}prstGeom") if sp_pr is not None else None
            prst = (prst_el.get("prst") or "") if prst_el is not None else ""
            if not has_cust and (not prst or (prst in _TRIVIAL_PRST_GEOMS and not descr and not title_attr)):
                continue
            txt = _el_plain_text(child)
            if len(txt) > 3:
                continue
            kind = "vector_shape"

        candidates.append(
            {
                "sid": sid,
                "ordinal": child_ord,
                "kind": kind,
                "box": box,
                "aspect": aspect,
                "descr": descr,
                "title": title_attr,
                "name": meaningful_name,
            }
        )


def _record_slide_icons(
    harvested: list[HarvestedIcon],
    icon_sheet_counts: dict[int, int],
    used_ids: set[str],
    s_idx,
    spath,
    sp_tree,
    slide_heading,
    title_hints_icons,
    candidates: list[dict[str, Any]],
    captions: list[tuple[int, int, int, int, str]],
) -> None:
    has_long_prose = any(len(_el_plain_text(sp)) > 80 for sp in sp_tree.findall(f"{{{_NS_P}}}sp"))
    is_icon_sheet = (title_hints_icons and len(candidates) >= 2) or (
        len(candidates) >= 6 and not has_long_prose
    )

    used_captions: set[int] = set()
    if is_icon_sheet and captions:
        candidates.sort(key=lambda c: (c["box"][1] // 200_000, c["box"][0]))
        for cand in candidates:
            ix, iy, icx, icy = cand["box"]
            icx_mid = ix + icx / 2.0
            ibot = iy + icy
            best_ci: int | None = None
            best_dist = float("inf")
            for ci, (cx0, cy0, ccx, ccy, ctxt) in enumerate(captions):
                if ci in used_captions:
                    continue
                ccx_mid = cx0 + ccx / 2.0
                dx = abs(ccx_mid - icx_mid)
                dy = cy0 - ibot
                if dx <= max(icx * 1.15, ccx * 0.65, 550_000) and -150_000 <= dy <= 680_000:
                    dist = dx + max(0.0, dy) * 1.5
                    if dist < best_dist:
                        best_dist = dist
                        best_ci = ci
            if best_ci is not None:
                used_captions.add(best_ci)
                cand["caption"] = captions[best_ci][4]

    slide_harvested = 0
    for cand in candidates:
        if len(harvested) >= _MAX_HARVESTED_ICONS:
            break
        descr = cand["descr"]
        title_attr = cand["title"]
        name_attr = cand["name"]
        caption = cand.get("caption", "")

        label = title_attr or caption or name_attr or (descr[:64] if descr else "")
        if not label:
            continue
        alt_text = descr or (
            f"{title_attr}: {caption}"
            if title_attr and caption and title_attr.lower() != caption.lower()
            else label
        )
        clean_lbl = re.sub(r"^(?:icon\s*[-:_]\s*|ic_)", "", label, flags=re.IGNORECASE).strip() or label
        base_slug = _slugify_icon(clean_lbl)
        icon_id = base_slug
        suffix = 2
        while icon_id in used_ids:
            icon_id = f"{base_slug[:42]}_{suffix}"
            suffix += 1
        used_ids.add(icon_id)

        cat = slide_heading if is_icon_sheet else ""
        tags = tuple(_icon_tokens(f"{clean_lbl} {alt_text}")[:10])
        _, _, cx, cy = cand["box"]
        harvested.append(
            HarvestedIcon(
                icon_id=icon_id,
                label=clean_lbl[:80],
                alt_text=alt_text[:200],
                category=cat[:64],
                kind=cand["kind"],
                slide_index=s_idx,
                slide_part=spath,
                shape_id=cand["sid"],
                width_emu=cx,
                height_emu=cy,
                aspect_ratio=cand["aspect"],
                tags=tags,
                shape_ordinal=int(cand["ordinal"]),
            )
        )
        slide_harvested += 1

    if is_icon_sheet and slide_harvested >= 2:
        icon_sheet_counts[s_idx] = slide_harvested


def harvest_pptx_icons(
    parts: dict[str, bytes],
    ordered_slides: list[str],
    slide_w: int,
    slide_h: int,
) -> tuple[list[HarvestedIcon], dict[int, int]]:
    """Scan a corporate `.pptx`/`.potx` slide pack for accessibility-labeled icons and icon-library slides.

    Discovers:
    1. `<p:pic>` SVG (`<asvg:svgBlip>`) or raster icons carrying accessibility `descr`/`title`/meaningful `name`
       (or paired with captions on an icon-sheet slide).
    2. `<p:grpSp>` grouped DrawingML vector icons (very common in corporate slide packs).
    3. `<p:sp>` native DrawingML vector icons (`<a:custGeom>` or non-trivial `<a:prstGeom>`).

    Returns `(harvested_icons, icon_sheet_counts_by_slide_index)`.
    """
    harvested: list[HarvestedIcon] = []
    icon_sheet_counts: dict[int, int] = {}
    used_ids: set[str] = set()
    max_w = min(_ICON_MAX_EMU, int(slide_w * 0.32))
    max_h = min(_ICON_MAX_EMU, int(slide_h * 0.35))

    for s_idx, spath in enumerate(ordered_slides[:120]):
        if len(harvested) >= _MAX_HARVESTED_ICONS:
            break
        raw_slide = parts.get(spath)
        if not raw_slide:
            continue
        try:
            sroot = _parse_xml(raw_slide)
        except Exception:
            continue
        sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
        if sp_tree is None:
            continue

        slide_heading = _extract_slide_heading(sroot)
        heading_low = slide_heading.lower()
        title_hints_icons = any(kw in heading_low for kw in _ICON_SHEET_KEYWORDS)
        slide_rels = _rel_map_for_slide(parts, spath)

        candidates: list[dict[str, Any]] = []
        captions: list[tuple[int, int, int, int, str]] = []

        _collect_icon_candidates(
            parts, slide_w, max_w, max_h, spath, sp_tree, slide_rels, candidates, captions
        )

        if not candidates:
            continue

        _record_slide_icons(
            harvested,
            icon_sheet_counts,
            used_ids,
            s_idx,
            spath,
            sp_tree,
            slide_heading,
            title_hints_icons,
            candidates,
            captions,
        )

    return harvested, icon_sheet_counts
