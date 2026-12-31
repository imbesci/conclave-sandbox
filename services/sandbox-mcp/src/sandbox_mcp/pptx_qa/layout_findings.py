from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _MAX_PAIRWISE_BOXES, _MAX_SHAPES_PER_SLIDE, _norm_txt, _safe_int
from sandbox_mcp.pptx_qa.geometry import _rect_intersection_area
from sandbox_mcp.pptx_qa.text_size import _estimate_lines
from sandbox_mcp.pptx_templates.package_paths import _rel_path_for, _resolve_part_key
from sandbox_mcp.pptx_templates.shape_reading import (
    _extract_bg_hex,
    _extract_solid_fill_hex,
    _extract_xfrm_bounds,
)
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P, _NS_REL, _REL_SLIDE_LAYOUT


def _collect_background_shapes(
    sroot,
    lroot,
    mroot,
    clr_scheme,
    clr_map,
    bg_shapes: list[tuple[str, tuple[int, int, int, int], str, bool]],
    text_boxes: list[dict[str, Any]],
) -> None:
    slide_shows_master = (sroot.get("showMasterSp") or "1").strip().lower() not in ("0", "false")
    layout_shows_master = lroot is None or (lroot.get("showMasterSp") or "1").strip().lower() not in (
        "0",
        "false",
    )
    bg_sources: list[tuple[str, LET._Element | None]] = []
    if slide_shows_master and layout_shows_master:
        bg_sources.append(("master", mroot))
    if slide_shows_master:
        bg_sources.append(("layout", lroot))

    for src_tag, src_root in bg_sources:
        if src_root is None:
            continue
        sp_tree = src_root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
        if sp_tree is None:
            continue
        for sp in sp_tree.findall(f"{{{_NS_P}}}sp")[:_MAX_SHAPES_PER_SLIDE]:
            if sp.find(f".//{{{_NS_P}}}ph") is not None:
                continue
            x, y, cx, cy = _extract_xfrm_bounds(sp)
            if cx <= 0 or cy <= 0:
                continue
            cnv = sp.find(f".//{{{_NS_P}}}cNvPr")
            sname = ((cnv.get("name") if cnv is not None else "") or f"{src_tag}_shape").strip()
            fill_hx = _extract_solid_fill_hex(sp.find(f"{{{_NS_P}}}spPr"), clr_scheme, clr_map)
            txt = "".join(t.text or "" for t in sp.findall(f".//{{{_NS_A}}}t")).strip()
            if fill_hx:
                bg_shapes.append((sname, (x, y, cx, cy), fill_hx, False))
            if txt:
                text_boxes.append(
                    {
                        "name": f"{src_tag}:{sname}",
                        "rect": (x, y, cx, cy),
                        "eff_rect": (x, y, cx, cy),
                        "text": txt,
                        "norm_text": _norm_txt(txt),
                        "is_master": True,
                    }
                )


def _report_text_overflow(
    s_idx, sname, full_txt, _add_issue, has_norm_autofit, est_h_emu, avail_h_emu
) -> None:
    if est_h_emu > int(avail_h_emu * (1.45 if has_norm_autofit else 1.18)):
        _add_issue(
            s_idx,
            "medium" if has_norm_autofit else "high",
            "text_overflow",
            sname,
            f"Text '{full_txt[:42]}' estimated height ({est_h_emu / 914400:.2f} in) exceeds box ({avail_h_emu / 914400:.2f} in)",
        )
    elif not has_norm_autofit and est_h_emu > int(avail_h_emu * 1.07):
        _add_issue(
            s_idx,
            "medium",
            "text_overflow",
            sname,
            f"Text '{full_txt[:42]}' tightly exceeds box height ({est_h_emu / 914400:.2f} in vs {avail_h_emu / 914400:.2f} in)",
        )


def _measure_table(scale, cx, tbl):
    col_ws = [
        _safe_int(gc.get("w"), 0)
        for gc in tbl.findall(f"{{{_NS_A}}}tblGrid/{{{_NS_A}}}gridCol")
        if _safe_int(gc.get("w"), 0) > 0
    ]
    min_cramp_w = int(580_000 * scale)
    cramped_cols = 0
    overflow_rows = 0
    rows_h_sum = 0
    for ri, tr in enumerate(tbl.findall(f"{{{_NS_A}}}tr")[:200]):
        tr_h = max(0, _safe_int(tr.get("h"), 0))
        row_over = False
        row_eff_h = tr_h
        for ci, tc in enumerate(tr.findall(f"{{{_NS_A}}}tc")[:40]):
            ctxt = "".join(t.text or "" for t in tc.findall(f".//{{{_NS_A}}}t")).strip()
            if not ctxt:
                continue
            cw = col_ws[ci] if ci < len(col_ws) else (cx // max(1, len(col_ws) or 1))
            if ri == 0 and cw < min_cramp_w and len(ctxt) >= 8:
                cramped_cols += 1
            rpr = tc.find(f".//{{{_NS_A}}}rPr")
            csz = _safe_int(rpr.get("sz") if rpr is not None else None, 0) or int(1100 * scale)
            cbold = rpr is not None and rpr.get("b") == "1"
            clines = _estimate_lines(ctxt, max(80_000, cw - int(160_000 * scale)), csz, bold=cbold)
            need_h = round((clines * (csz / 100.0) * 1.18) * 12_700.0) + int(60_000 * scale)
            row_eff_h = max(row_eff_h, need_h)
            if tr_h > 0 and need_h > int(tr_h * 1.28):
                row_over = True
        rows_h_sum += max(tr_h, row_eff_h)
        if row_over:
            overflow_rows += 1
    return cramped_cols, overflow_rows, rows_h_sum


def _report_overlaps(
    s_idx,
    slide_occluders: list[tuple[int, int, int, int]],
    text_boxes: list[dict[str, Any]],
    table_boxes: list[tuple[str, tuple[int, int, int, int]]],
    _add_issue,
) -> None:
    visible_boxes: list[dict[str, Any]] = []
    for tb in text_boxes:
        if tb["is_master"] and slide_occluders:
            tr = tb["rect"]
            t_area = max(1, tr[2] * tr[3])
            if any(_rect_intersection_area(tr, occ) / t_area >= 0.55 for occ in slide_occluders):
                continue
        visible_boxes.append(tb)
    pair_boxes = visible_boxes[:_MAX_PAIRWISE_BOXES]
    n_tb = len(pair_boxes)
    for i in range(n_tb):
        a = pair_boxes[i]
        ar = a["eff_rect"]
        area_a = max(1, ar[2] * ar[3])
        for j in range(i + 1, n_tb):
            b = pair_boxes[j]
            if a["is_master"] and b["is_master"]:
                continue
            br = b["eff_rect"]
            inter = _rect_intersection_area(ar, br)
            if inter <= 0:
                continue
            min_area = min(area_a, max(1, br[2] * br[3]))
            overlap_ratio = inter / min_area
            if a["is_master"] != b["is_master"]:
                na, nb = a["norm_text"], b["norm_text"]
                if na and nb and (na == nb or (overlap_ratio >= 0.45 and (na in nb or nb in na))):
                    continue
            if overlap_ratio >= 0.14:
                _add_issue(
                    s_idx,
                    "high",
                    "text_overlap",
                    f"{a['name']} / {b['name']}",
                    f"'{a['text'][:28]}' overlaps '{b['text'][:28]}' ({overlap_ratio * 100:.0f}% overlap)",
                )
        for tname, tr in table_boxes:
            inter = _rect_intersection_area(ar, tr)
            if inter > 0 and (inter / area_a) >= 0.12:
                _add_issue(
                    s_idx,
                    "high",
                    "text_overlap",
                    f"{a['name']} / {tname}",
                    f"Text '{a['text'][:32]}' overlaps table '{tname}'",
                )


def _score_layout(
    slide_indices: list[int] | set[int] | None, ordered, wanted, issues: list[dict[str, Any]]
) -> dict[str, Any]:
    high_n = sum(1 for x in issues if x["severity"] == "high")
    med_n = sum(1 for x in issues if x["severity"] == "medium")
    low_n = sum(1 for x in issues if x["severity"] == "low")
    score = max(0, 100 - high_n * 12 - med_n * 4 - low_n)
    sev_rank = {"high": 0, "medium": 1, "low": 2}
    issues.sort(key=lambda x: (sev_rank.get(x["severity"], 9), x["slide_index"], x["code"]))

    res: dict[str, Any] = {
        "score": score,
        "passed": high_n == 0 and score >= 80,
        "slide_count": len(ordered),
        "issue_count": len(issues),
        "high_count": high_n,
        "medium_count": med_n,
        "issues": issues[:25],
    }
    if slide_indices is not None:
        res["audited_slides"] = wanted
    return res


def _find_layout_and_master(parts: dict[str, bytes], cat, layout_by_part, spath, _get_xml):
    layout_part: str | None = None
    sr_path = _rel_path_for(spath)
    if sr_path in parts:
        rroot = _get_xml(sr_path)
        if rroot is not None:
            for rel in rroot.findall(f"{{{_NS_REL}}}Relationship"):
                if rel.get("Type") == _REL_SLIDE_LAYOUT:
                    layout_part = _resolve_part_key(parts, spath, rel.get("Target", "")) or None
                    break
    lay_spec = layout_by_part.get(layout_part or "")
    master_part = lay_spec.master_part if lay_spec else cat.master_part
    lroot = _get_xml(layout_part)
    mroot = _get_xml(master_part)
    return lay_spec, lroot, mroot


def _slide_background_and_placeholders(cat, sroot, lay_spec, clr_scheme, clr_map):
    slide_bg = (
        _extract_bg_hex(sroot, clr_scheme, clr_map)
        or (lay_spec.bg_hex if lay_spec else None)
        or cat.master_bg_hex
        or clr_scheme.get(clr_map.get("bg1", "lt1"))
        or "FFFFFF"
    )

    ph_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]] = {}
    if lay_spec:
        for ph in lay_spec.placeholders:
            if ph.cx > 0 and ph.cy > 0:
                ph_bounds[(ph.ph_type, ph.idx)] = (ph.x, ph.y, ph.cx, ph.cy)
                ph_bounds.setdefault((ph.ph_type, None), (ph.x, ph.y, ph.cx, ph.cy))
    return slide_bg, ph_bounds


def _paragraph_spacing(p_el):
    ppr = p_el.find(f"{{{_NS_A}}}pPr")
    mar_l = max(0, _safe_int(ppr.get("marL") if ppr is not None else None, 0))
    spc_aft_pt = 0.0
    if ppr is not None:
        sa = ppr.find(f"{{{_NS_A}}}spcAft/{{{_NS_A}}}spcPts")
        if sa is not None:
            spc_aft_pt = max(0, _safe_int(sa.get("val"), 0)) / 100.0
    ln_mult = 1.20
    if ppr is not None:
        lp = ppr.find(f"{{{_NS_A}}}lnSpc/{{{_NS_A}}}spcPct")
        if lp is not None:
            ln_val = _safe_int(lp.get("val"), 120_000)
            if ln_val > 0:
                ln_mult = max(1.05, min(1.5, ln_val / 100_000.0))
    return mar_l, spc_aft_pt, ln_mult


def _report_low_contrast(
    slide_h, s_idx, sname, y, _add_issue, sample_fg: str | None, eff_bg, cr, is_large
) -> None:
    if cr < 3.0:
        _add_issue(
            s_idx,
            "high",
            "low_contrast",
            sname,
            f"Text #{sample_fg} on #{eff_bg} has poor contrast ({cr:.2f}:1)",
        )
    elif not is_large and cr < 3.8 and y < int(slide_h * 0.88):
        _add_issue(
            s_idx,
            "medium",
            "low_contrast",
            sname,
            f"Body text #{sample_fg} on #{eff_bg} has low contrast ({cr:.2f}:1)",
        )


def _report_table_problems(s_idx, _add_issue, tname, cramped_cols, overflow_rows) -> None:
    if cramped_cols:
        _add_issue(
            s_idx,
            "medium",
            "table_cramped",
            tname,
            f"{cramped_cols} narrow column(s) below readable width",
        )
    if overflow_rows:
        _add_issue(
            s_idx,
            "medium",
            "table_overflow",
            tname,
            f"{overflow_rows} table row(s) have wrapped text taller than row height",
        )
