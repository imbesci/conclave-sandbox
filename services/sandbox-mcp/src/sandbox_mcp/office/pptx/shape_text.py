from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.office.pptx.layout_checks import _safe_int_attr
from sandbox_mcp.office.xml_names import _NS_A, _NS_P


def _shape_text_snapshot(sp: LET._Element) -> list[str]:
    out: list[str] = []
    for p_el in sp.findall(f".//{{{_NS_A}}}p"):
        out.append("".join(t.text or "" for t in p_el.findall(f".//{{{_NS_A}}}t")))
    return out


def _collect_slide_text_boxes(
    slide_root: LET._Element, *, limit: int = 250
) -> list[tuple[LET._Element, int, int, int]]:
    """Precompute `(sp_el, x, y, cx)` for up to `limit` text shapes on a slide so batch `replace_text`
    autofitting stays O(N) instead of O(N^2) on large slides (Low #3)."""
    out: list[tuple[LET._Element, int, int, int]] = []
    for other in slide_root.findall(f".//{{{_NS_P}}}sp")[:limit]:
        if not any((t.text or "").strip() for t in other.findall(f".//{{{_NS_A}}}t")):
            continue
        oxfrm = other.find(f"{{{_NS_P}}}spPr/{{{_NS_A}}}xfrm")
        if oxfrm is None:
            continue
        ooff = oxfrm.find(f"{{{_NS_A}}}off")
        oext = oxfrm.find(f"{{{_NS_A}}}ext")
        if ooff is None or oext is None:
            continue
        ox = _safe_int_attr(ooff.get("x"), -(10**12) - 1)
        oy = _safe_int_attr(ooff.get("y"), -(10**12) - 1)
        ocx = _safe_int_attr(oext.get("cx"), 0)
        if ox < -(10**12) or oy < -(10**12) or ocx <= 0:
            continue
        out.append((other, ox, oy, ocx))
    return out


def _est_lines(avail_w_emu, text_s: str, sz_val: int, is_b: bool) -> int:
    clean = text_s.strip()
    if not clean:
        return 1
    pt = max(6.0, sz_val / 100.0)
    w_pt = max(12.0, avail_w_emu / 12_700.0)
    up_r = sum(1 for c in clean if c.isupper()) / max(1, len(clean))
    c_fac = 0.64 if (up_r >= 0.65 and (is_b or pt >= 24.0)) else (0.58 if is_b else 0.54)
    cpl = max(2.0, w_pt / (pt * c_fac))
    words = clean.split()
    if not words:
        return 1
    cur = 0
    lines = 1
    for wd in words:
        wl = len(wd)
        if cur == 0:
            if wl > cpl:
                lines += max(1, int((wl + cpl - 0.01) // cpl)) - 1
                cur = int(wl % max(1, int(cpl)))
            else:
                cur = wl
        elif cur + 1 + wl <= cpl:
            cur += 1 + wl
        else:
            lines += 1
            if wl > cpl:
                lines += max(1, int((wl + cpl - 0.01) // cpl)) - 1
                cur = int(wl % max(1, int(cpl)))
            else:
                cur = wl
    return max(1, lines)


def _fits(avail_h_emu, avail_w_emu, max_sz, para_infos, scale_f: float, *, force_single_line: bool) -> bool:
    total_h_pt = 0.0
    for txt, psz, pbold in para_infos:
        eff_sz = max(700, round((psz or max_sz) * scale_f))
        lines = _est_lines(avail_w_emu, txt, eff_sz, pbold)
        if force_single_line and txt.strip() and lines > 1:
            return False
        total_h_pt += lines * (eff_sz / 100.0) * 1.18
    return total_h_pt <= (avail_h_emu / 12_700.0) * 0.98


def _shrink_to_fit(
    orig_paras: list[str],
    txbody,
    body_pr,
    para_infos: list[tuple[str, int, bool]],
    max_sz,
    avail_w_emu,
    avail_h_emu,
) -> bool:
    orig_nonempty = [t.strip() for t in orig_paras if t.strip()]
    new_nonempty = [t.strip() for t, _, _ in para_infos if t.strip()]
    was_single_line = (
        len(orig_nonempty) == 1
        and len(new_nonempty) == 1
        and _est_lines(avail_w_emu, orig_nonempty[0], max_sz, any(b for _, _, b in para_infos)) == 1
        and (avail_h_emu / 12_700.0) < (max_sz / 100.0) * 2.15
    )

    if _fits(avail_h_emu, avail_w_emu, max_sz, para_infos, 1.0, force_single_line=was_single_line):
        return False

    chosen_scale = 0.42
    for pct in range(96, 39, -2):
        sc = pct / 100.0
        if _fits(avail_h_emu, avail_w_emu, max_sz, para_infos, sc, force_single_line=was_single_line):
            chosen_scale = sc
            break
    else:
        if was_single_line:
            for pct in range(96, 39, -2):
                sc = pct / 100.0
                if _fits(avail_h_emu, avail_w_emu, max_sz, para_infos, sc, force_single_line=False):
                    chosen_scale = sc
                    break

    for rpr_tag in (f".//{{{_NS_A}}}rPr", f".//{{{_NS_A}}}endParaRPr", f".//{{{_NS_A}}}defRPr"):
        for rpr in txbody.findall(rpr_tag):
            sv_int = _safe_int_attr(rpr.get("sz"), 0)
            if sv_int > 0:
                new_sv = max(700, round((sv_int * chosen_scale) / 50.0) * 50)
                rpr.set("sz", str(new_sv))

    if body_pr is not None:
        for old_af in (
            body_pr.find(f"{{{_NS_A}}}noAutofit"),
            body_pr.find(f"{{{_NS_A}}}spAutoFit"),
            body_pr.find(f"{{{_NS_A}}}normAutofit"),
        ):
            if old_af is not None:
                body_pr.remove(old_af)
        prst_warp = body_pr.find(f"{{{_NS_A}}}prstTxWarp")
        insert_idx = (list(body_pr).index(prst_warp) + 1) if prst_warp is not None else 0
        body_pr.insert(insert_idx, LET.Element(f"{{{_NS_A}}}normAutofit"))
    return True


def _autofit_edited_pptx_shape(
    sp: LET._Element,
    *,
    orig_paras: list[str],
    slide_root: LET._Element,
    slide_w: int,
    slide_h: int,
    neighbor_boxes: list[tuple[LET._Element, int, int, int]] | None = None,
) -> bool:
    """Scale down explicit `<a:rPr sz=...>` when replacement text on a cloned/edited shape would overflow its
    fixed box (`cx, cy`) or wrap a single-line display headline into a neighboring shape directly below!"""
    xfrm = sp.find(f"{{{_NS_P}}}spPr/{{{_NS_A}}}xfrm")
    if xfrm is None:
        return False
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return False
    try:
        x, y = int(off.get("x", "0")), int(off.get("y", "0"))
        cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
    except ValueError:
        return False
    if cx <= 0 or cy <= 0:
        return False

    txbody = sp.find(f"{{{_NS_P}}}txBody")
    if txbody is None:
        return False
    body_pr = txbody.find(f"{{{_NS_A}}}bodyPr")
    l_ins = _safe_int_attr(body_pr.get("lIns") if body_pr is not None else None, 91_440)
    r_ins = _safe_int_attr(body_pr.get("rIns") if body_pr is not None else None, 91_440)
    t_ins = _safe_int_attr(body_pr.get("tIns") if body_pr is not None else None, 45_720)
    b_ins = _safe_int_attr(body_pr.get("bIns") if body_pr is not None else None, 45_720)

    p_els = txbody.findall(f"{{{_NS_A}}}p")
    para_infos: list[tuple[str, int, bool]] = []
    max_sz = 0
    for p_el in p_els:
        txt = "".join(t.text or "" for t in p_el.findall(f".//{{{_NS_A}}}t"))
        p_sz = 0
        p_bold = False
        for rpr in p_el.findall(f".//{{{_NS_A}}}rPr"):
            sv_int = _safe_int_attr(rpr.get("sz"), 0)
            if sv_int > 0:
                p_sz = max(p_sz, sv_int)
            if rpr.get("b") == "1":
                p_bold = True
        if p_sz == 0:
            end_rpr = p_el.find(f"{{{_NS_A}}}endParaRPr")
            if end_rpr is not None:
                p_sz = _safe_int_attr(end_rpr.get("sz"), 0)
        if p_sz > 0:
            max_sz = max(max_sz, p_sz)
        para_infos.append((txt, p_sz, p_bold))
    if max_sz <= 0 or not any(t.strip() for t, _, _ in para_infos):
        return False

    avail_w_emu = max(120_000, cx - l_ins - r_ins)
    eff_cy = min(cy, max(120_000, slide_h - y - 45_720))
    boxes = neighbor_boxes if neighbor_boxes is not None else _collect_slide_text_boxes(slide_root)
    for other, ox, oy, ocx in boxes:
        if other is sp:
            continue
        if oy > y and oy < y + eff_cy + int(slide_h * 0.03) and (ox < x + cx and ox + ocx > x):
            eff_cy = min(eff_cy, max(120_000, oy - y - 35_000))
    avail_h_emu = max(100_000, eff_cy - t_ins - b_ins)

    return _shrink_to_fit(orig_paras, txbody, body_pr, para_infos, max_sz, avail_w_emu, avail_h_emu)
