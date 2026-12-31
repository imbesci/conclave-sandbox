from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import (
    _MAX_AUDITED_SLIDES,
    _MAX_SHAPES_PER_SLIDE,
    _STD_SLIDE_H,
    _STD_SLIDE_W,
    _is_opaque_solid_fill,
    _local_name,
    _norm_txt,
    _ordered_slide_parts,
    _safe_int,
)
from sandbox_mcp.pptx_qa.geometry import _point_in_rect
from sandbox_mcp.pptx_qa.layout_findings import (
    _collect_background_shapes,
    _find_layout_and_master,
    _measure_table,
    _paragraph_spacing,
    _report_low_contrast,
    _report_overlaps,
    _report_table_problems,
    _report_text_overflow,
    _score_layout,
    _slide_background_and_placeholders,
)
from sandbox_mcp.pptx_qa.text_size import _estimate_paragraph_height_pt, _extract_placeholder_default_style
from sandbox_mcp.pptx_templates.colors import contrast_ratio
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template
from sandbox_mcp.pptx_templates.package_paths import _parse_xml
from sandbox_mcp.pptx_templates.shape_reading import _extract_solid_fill_hex, _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.theme_reading import _apply_clr_map_override
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def audit_pptx_layout(
    parts: dict[str, bytes],
    *,
    slide_indices: list[int] | set[int] | None = None,
) -> dict[str, Any]:
    """Run deterministic geometric & visual quality checks across slides in an OOXML `.pptx` package.

    When `slide_indices` is provided (e.g. from `mutate_pptx`), audits only those 0-based slide
    indices so untouched pre-existing slides are not reported as mutation defects (H3e).
    """
    cat = inspect_pptx_template(parts)
    slide_w, slide_h = cat.slide_w, cat.slide_h
    scale = max(0.75, min(2.0, min(slide_w / _STD_SLIDE_W, slide_h / _STD_SLIDE_H)))
    ordered = _ordered_slide_parts(parts)
    layout_by_part = {lay.part: lay for lay in cat.layouts}

    if slide_indices is not None:
        wanted = sorted({int(i) for i in slide_indices if 0 <= int(i) < len(ordered)})[:_MAX_AUDITED_SLIDES]
    else:
        wanted = list(range(min(len(ordered), _MAX_AUDITED_SLIDES)))

    parsed_cache: dict[str, LET._Element | None] = {}

    def _get_xml(part_name: str | None) -> LET._Element | None:
        if not part_name or part_name not in parts:
            return None
        if part_name not in parsed_cache:
            try:
                parsed_cache[part_name] = _parse_xml(parts[part_name])
            except Exception:
                parsed_cache[part_name] = None
        return parsed_cache[part_name]

    issues: list[dict[str, Any]] = []
    seen_keys: set[tuple[Any, ...]] = set()

    def _add_issue(slide_idx: int, severity: str, code: str, shape: str, detail: str) -> None:
        key = (slide_idx, code, shape[:48])
        if key in seen_keys:
            return
        seen_keys.add(key)
        issues.append(
            {
                "slide_index": slide_idx,
                "severity": severity,
                "code": code,
                "shape": shape[:64],
                "detail": detail[:220],
            }
        )

    tol = round(55_000 * scale)

    for s_idx in wanted:
        spath = ordered[s_idx]
        sroot = _get_xml(spath)
        if sroot is None:
            continue

        lay_spec, lroot, mroot = _find_layout_and_master(parts, cat, layout_by_part, spath, _get_xml)

        clr_scheme = lay_spec.clr_scheme if lay_spec else cat.clr_scheme
        base_map = lay_spec.clr_map if lay_spec else cat.clr_map
        clr_map = _apply_clr_map_override(base_map, sroot)

        slide_bg, ph_bounds = _slide_background_and_placeholders(cat, sroot, lay_spec, clr_scheme, clr_map)

        bg_shapes: list[tuple[str, tuple[int, int, int, int], str, bool]] = []
        slide_occluders: list[tuple[int, int, int, int]] = []
        pic_rects: list[tuple[int, int, int, int]] = []
        text_boxes: list[dict[str, Any]] = []
        table_boxes: list[tuple[str, tuple[int, int, int, int]]] = []

        _collect_background_shapes(sroot, lroot, mroot, clr_scheme, clr_map, bg_shapes, text_boxes)

        sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
        if sp_tree is None:
            continue

        for node in list(sp_tree)[:_MAX_SHAPES_PER_SLIDE]:
            tag = _local_name(node.tag)
            if tag == "pic":
                px, py, pcx, pcy = _extract_xfrm_bounds(node)
                if pcx > 0 and pcy > 0:
                    pic_rects.append((px, py, pcx, pcy))
                    slide_occluders.append((px, py, pcx, pcy))
                continue
            if tag == "sp":
                cnv = node.find(f".//{{{_NS_P}}}cNvPr")
                sname = ((cnv.get("name") if cnv is not None else "") or "Shape").strip()
                x, y, cx, cy = _extract_xfrm_bounds(node)
                ph_el = node.find(f".//{{{_NS_P}}}ph")
                ph_type: str | None = None
                ph_idx: str | None = None
                if ph_el is not None:
                    ph_type = (ph_el.get("type") or "obj").strip()
                    ph_idx = ph_el.get("idx")
                    if cx <= 0 or cy <= 0:
                        inherited = (
                            ph_bounds.get((ph_type, ph_idx))
                            or ph_bounds.get((ph_type, None))
                            or (ph_bounds.get(("body", None)) if ph_type == "obj" else None)
                        )
                        if inherited:
                            x, y, cx, cy = inherited
                if cx <= 0 or cy <= 0:
                    continue

                sp_pr_node = node.find(f"{{{_NS_P}}}spPr")
                fill_hx = _extract_solid_fill_hex(sp_pr_node, clr_scheme, clr_map)
                fill_opaque = bool(fill_hx) and _is_opaque_solid_fill(sp_pr_node)
                txbody = node.find(f"{{{_NS_P}}}txBody")
                p_els = txbody.findall(f"{{{_NS_A}}}p") if txbody is not None else []
                full_txt = "\n".join(
                    "".join(t.text or "" for t in p.findall(f".//{{{_NS_A}}}t")).strip() for p in p_els
                ).strip()

                if fill_hx and not full_txt:
                    area_frac = (cx * cy) / max(1, slide_w * slide_h)
                    is_hairline_rule = any(k in sname for k in ("Rule", "Track", "Divider")) or min(
                        cx, cy
                    ) <= int(24_000 * scale)
                    is_accent_bar = (
                        not is_hairline_rule
                        and area_frac < 0.06
                        and (
                            cy <= int(140_000 * scale)
                            or cx <= int(140_000 * scale)
                            or any(k in sname for k in ("Bar", "Accent", "Stripe", "Node"))
                        )
                    )
                    if is_accent_bar:
                        mid_x, mid_y = x + cx // 2, y + cy // 2
                        under_bg = slide_bg
                        for _, br, bhx, _ in reversed(bg_shapes):
                            if _point_in_rect(mid_x, mid_y, br):
                                under_bg = bhx
                                break
                        if contrast_ratio(fill_hx, under_bg) < 1.35:
                            _add_issue(
                                s_idx,
                                "medium",
                                "invisible_accent",
                                sname,
                                f"Accent fill #{fill_hx} blends into underlying surface #{under_bg} (contrast {contrast_ratio(fill_hx, under_bg):.2f}:1)",
                            )
                    bg_shapes.append((sname, (x, y, cx, cy), fill_hx, is_accent_bar))
                    if fill_opaque:
                        slide_occluders.append((x, y, cx, cy))
                    continue

                if not full_txt:
                    continue

                if fill_hx:
                    bg_shapes.append((sname, (x, y, cx, cy), fill_hx, False))
                    if fill_opaque:
                        slide_occluders.append((x, y, cx, cy))

                body_pr = txbody.find(f"{{{_NS_A}}}bodyPr") if txbody is not None else None
                has_norm_autofit = body_pr is not None and body_pr.find(f"{{{_NS_A}}}normAutofit") is not None
                l_ins = _safe_int(body_pr.get("lIns") if body_pr is not None else None, 91_440)
                r_ins = _safe_int(body_pr.get("rIns") if body_pr is not None else None, 91_440)
                t_ins = _safe_int(body_pr.get("tIns") if body_pr is not None else None, 45_720)
                b_ins = _safe_int(body_pr.get("bIns") if body_pr is not None else None, 45_720)

                def_sz, def_bold, _, inh_fg = (
                    _extract_placeholder_default_style(
                        lroot, mroot, ph_type, ph_idx, scale=scale, clr_scheme=clr_scheme, clr_map=clr_map
                    )
                    if ph_type
                    else (int(1400 * scale), False, None, None)
                )
                est_h_pt = 0.0
                min_eff_sz = 999_999
                max_eff_sz = 0
                sample_fg: str | None = None
                avail_w = max(100_000, cx - l_ins - r_ins)

                for p_el in p_els:
                    ptxt = "".join(t.text or "" for t in p_el.findall(f".//{{{_NS_A}}}t")).strip()
                    if not ptxt:
                        continue
                    if sample_fg is None:
                        for rpr in p_el.findall(f".//{{{_NS_A}}}rPr"):
                            c_hx = _extract_solid_fill_hex(rpr, clr_scheme, clr_map)
                            if c_hx:
                                sample_fg = c_hx
                                break

                    mar_l, spc_aft_pt, ln_mult = _paragraph_spacing(p_el)

                    p_h_pt, p_min_sz, p_max_sz = _estimate_paragraph_height_pt(
                        p_el,
                        max(100_000, avail_w - mar_l),
                        def_sz=def_sz,
                        def_bold=def_bold,
                        ln_mult=ln_mult,
                    )
                    min_eff_sz = min(min_eff_sz, p_min_sz)
                    max_eff_sz = max(max_eff_sz, p_max_sz)
                    est_h_pt += p_h_pt + spc_aft_pt

                if sample_fg is None and inh_fg is not None:
                    sample_fg = inh_fg

                est_h_emu = round(est_h_pt * 12_700.0)
                avail_h_emu = max(80_000, cy - t_ins - b_ins)

                _report_text_overflow(
                    s_idx, sname, full_txt, _add_issue, has_norm_autofit, est_h_emu, avail_h_emu
                )

                eff_h = max(cy, est_h_emu + t_ins + b_ins) if not has_norm_autofit else cy
                if x < -tol or y < -tol or x + cx > slide_w + tol or y + eff_h > slide_h + tol:
                    over_in = (
                        max(
                            max(0, -x),
                            max(0, -y),
                            max(0, (x + cx) - slide_w),
                            max(0, (y + eff_h) - slide_h),
                        )
                        / 914_400.0
                    )
                    _add_issue(
                        s_idx,
                        "high" if over_in > 0.15 * scale else "medium",
                        "out_of_bounds",
                        sname,
                        f"Text shape '{full_txt[:36]}' extends {over_in:.2f} in past slide edge",
                    )

                if min_eff_sz < 999_999 and y < int(slide_h * 0.88):
                    norm_pt = (min_eff_sz / 100.0) / scale
                    if norm_pt < 7.8:
                        _add_issue(
                            s_idx,
                            "medium",
                            "tiny_font",
                            sname,
                            f"Effective font size {min_eff_sz / 100.0:.1f}pt ({norm_pt:.1f}pt normalized at {scale:.2f}x canvas) is below 8pt floor",
                        )

                if sample_fg:
                    mid_x, mid_y = x + cx // 2, y + cy // 2
                    over_pic = (not fill_hx) and any(_point_in_rect(mid_x, mid_y, pr) for pr in pic_rects)
                    if not over_pic:
                        eff_bg = fill_hx or slide_bg
                        if not fill_hx:
                            for _, br, bhx, _ in reversed(bg_shapes):
                                if _point_in_rect(mid_x, mid_y, br):
                                    eff_bg = bhx
                                    break
                        cr = contrast_ratio(sample_fg, eff_bg)
                        is_large = (max_eff_sz / 100.0) >= (18.0 * scale)
                        _report_low_contrast(
                            slide_h, s_idx, sname, y, _add_issue, sample_fg, eff_bg, cr, is_large
                        )

                text_boxes.append(
                    {
                        "name": sname,
                        "rect": (x, y, cx, cy),
                        "eff_rect": (x, y, cx, eff_h),
                        "text": full_txt,
                        "norm_text": _norm_txt(full_txt),
                        "is_master": False,
                    }
                )

            elif tag == "graphicFrame":
                tbl = node.find(f".//{{{_NS_A}}}tbl")
                if tbl is None:
                    continue
                cnv = node.find(f".//{{{_NS_P}}}cNvPr")
                tname = ((cnv.get("name") if cnv is not None else "") or "Table").strip()
                x, y, cx, cy = _extract_xfrm_bounds(node)
                if cx <= 0 or cy <= 0:
                    continue

                cramped_cols, overflow_rows, rows_h_sum = _measure_table(scale, cx, tbl)

                eff_tbl_h = max(cy, rows_h_sum)
                table_boxes.append((tname, (x, y, cx, eff_tbl_h)))
                if x < -tol or y < -tol or x + cx > slide_w + tol or y + eff_tbl_h > slide_h + tol:
                    over_in = (
                        max(
                            max(0, -x),
                            max(0, -y),
                            max(0, (x + cx) - slide_w),
                            max(0, (y + eff_tbl_h) - slide_h),
                        )
                        / 914_400.0
                    )
                    _add_issue(
                        s_idx,
                        "high" if over_in > 0.12 * scale else "medium",
                        "out_of_bounds",
                        tname,
                        f"Table extends {over_in:.2f} in outside slide bounds",
                    )
                _report_table_problems(s_idx, _add_issue, tname, cramped_cols, overflow_rows)

        _report_overlaps(s_idx, slide_occluders, text_boxes, table_boxes, _add_issue)

    return _score_layout(slide_indices, ordered, wanted, issues)
