from __future__ import annotations

import math
import re

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _local_name, _safe_int
from sandbox_mcp.pptx_templates.shape_reading import _extract_solid_fill_hex
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def _estimate_lines(text: str, avail_w_emu: int, sz_hundredths: int, *, bold: bool = False) -> int:
    clean = text.strip()
    if not clean:
        return 0
    w_pt = max(14.0, avail_w_emu / 12_700.0)
    pt = max(6.0, sz_hundredths / 100.0)
    up_ratio = sum(1 for c in clean if c.isupper()) / max(1, len(clean))
    c_fac = 0.62 if (up_ratio >= 0.65 and (bold or pt >= 24.0)) else (0.56 if bold else 0.53)
    cpl = max(2.0, w_pt / (pt * c_fac))
    total = 0
    for seg in clean.splitlines() or [""]:
        words = seg.split()
        if not words:
            total += 1
            continue
        cur = 0
        lines = 1
        for wd in words:
            wl = len(wd)
            if cur == 0:
                if wl > cpl:
                    lines += math.ceil(wl / cpl) - 1
                    cur = int(wl % max(1, int(cpl)))
                else:
                    cur = wl
            elif cur + 1 + wl <= cpl:
                cur += 1 + wl
            else:
                lines += 1
                if wl > cpl:
                    lines += math.ceil(wl / cpl) - 1
                    cur = int(wl % max(1, int(cpl)))
                else:
                    cur = wl
        total += lines
    return max(1, total)


def _char_width_pt(text: str, sz_hundredths: int, *, bold: bool) -> float:
    pt = max(6.0, sz_hundredths / 100.0)
    if not text:
        return 0.0
    up_ratio = sum(1 for c in text if c.isupper()) / max(1, len(text))
    c_fac = 0.62 if (up_ratio >= 0.65 and (bold or pt >= 24.0)) else (0.56 if bold else 0.53)
    return len(text) * pt * c_fac


def _estimate_paragraph_height_pt(
    p_el: LET._Element,
    avail_w_emu: int,
    *,
    def_sz: int,
    def_bold: bool,
    ln_mult: float,
) -> tuple[float, int, int]:
    """Measure a paragraph run-by-run so mixed run sizes (e.g. 36pt KPI figure + 14pt subtitle
    on one line) wrap and compute line height accurately instead of inflating every token to the
    largest run size (H3c). Returns `(height_pt, min_sz, max_sz)`."""
    w_pt = max(14.0, avail_w_emu / 12_700.0)
    min_sz = 999_999
    max_sz = 0

    segments: list[list[tuple[str, int, bool]]] = [[]]
    for ch in p_el:
        loc = _local_name(ch.tag)
        if loc == "br":
            segments.append([])
            continue
        if loc not in ("r", "fld"):
            continue
        t_el = ch.find(f"{{{_NS_A}}}t")
        if t_el is None or not t_el.text:
            continue
        rpr = ch.find(f"{{{_NS_A}}}rPr")
        rsz = _safe_int(rpr.get("sz") if rpr is not None else None, 0)
        if rsz <= 0:
            rsz = def_sz
        rbold = (rpr.get("b") == "1") if (rpr is not None and rpr.get("b") is not None) else def_bold
        min_sz = min(min_sz, rsz)
        max_sz = max(max_sz, rsz)
        raw_t = t_el.text
        for si, part in enumerate(raw_t.split("\n")):
            if si > 0:
                segments.append([])
            if part:
                segments[-1].append((part, rsz, rbold))

    if max_sz == 0:
        return 0.0, def_sz, def_sz

    total_h_pt = 0.0
    for seg in segments:
        if not seg or not "".join(t for t, _, _ in seg).strip():
            continue
        cur_w = 0.0
        cur_line_pt = 0.0
        for run_txt, rsz, rbold in seg:
            pt = max(6.0, rsz / 100.0)
            tokens = re.findall(r"\S+|\s+", run_txt)
            for tok in tokens:
                tw = _char_width_pt(tok, rsz, bold=rbold)
                if tok.isspace():
                    if cur_w > 0.0:
                        cur_w += tw
                    continue
                if cur_w == 0.0:
                    if tw > w_pt:
                        extra_lines = max(1, math.ceil(tw / w_pt))
                        total_h_pt += (extra_lines - 1) * pt * ln_mult
                        cur_w = tw % w_pt
                        cur_line_pt = pt
                    else:
                        cur_w = tw
                        cur_line_pt = max(cur_line_pt, pt)
                elif cur_w + tw <= w_pt:
                    cur_w += tw
                    cur_line_pt = max(cur_line_pt, pt)
                else:
                    total_h_pt += max(cur_line_pt, 6.0) * ln_mult
                    if tw > w_pt:
                        extra_lines = max(1, math.ceil(tw / w_pt))
                        total_h_pt += (extra_lines - 1) * pt * ln_mult
                        cur_w = tw % w_pt
                        cur_line_pt = pt
                    else:
                        cur_w = tw
                        cur_line_pt = pt
        if cur_line_pt > 0.0:
            total_h_pt += cur_line_pt * ln_mult

    return total_h_pt, min_sz, max_sz


class _InheritedStyle:
    """The size, weight, alignment and colour found so far; the first one found is kept."""

    def __init__(self, clr_scheme: dict[str, str] | None, clr_map: dict[str, str] | None) -> None:
        self.clr_scheme, self.clr_map = clr_scheme, clr_map
        self.size: int | None = None
        self.bold: bool | None = None
        self.align: str | None = None
        self.color: str | None = None

    def is_complete(self) -> bool:
        return self.size is not None and self.align is not None and self.color is not None

    def read_shape(self, sp: LET._Element) -> None:
        for ppr_tag in (f".//{{{_NS_A}}}lvl1pPr", f".//{{{_NS_A}}}p/{{{_NS_A}}}pPr"):
            ppr = sp.find(ppr_tag)
            if ppr is not None and self.align is None and ppr.get("algn"):
                self.align = ppr.get("algn")
        for rpr_tag in (
            f".//{{{_NS_A}}}lvl1pPr/{{{_NS_A}}}defRPr",
            f".//{{{_NS_A}}}p/{{{_NS_A}}}r/{{{_NS_A}}}rPr",
            f".//{{{_NS_A}}}rPr",
            f".//{{{_NS_A}}}endParaRPr",
        ):
            rpr = sp.find(rpr_tag)
            if rpr is None:
                continue
            if self.size is None:
                sv = _safe_int(rpr.get("sz"), 0)
                if sv > 0:
                    self.size = sv
            if self.bold is None and rpr.get("b") is not None:
                self.bold = rpr.get("b") == "1"
            if self.color is None and self.clr_scheme is not None and self.clr_map is not None:
                hx = _extract_solid_fill_hex(rpr, self.clr_scheme, self.clr_map)
                if hx:
                    self.color = hx

    def read_master_level(self, lvl1: LET._Element) -> None:
        if self.align is None and lvl1.get("algn"):
            self.align = lvl1.get("algn")
        def_rpr = lvl1.find(f"{{{_NS_A}}}defRPr")
        if def_rpr is not None:
            if self.size is None:
                sv = _safe_int(def_rpr.get("sz"), 0)
                if sv > 0:
                    self.size = sv
            if self.bold is None and def_rpr.get("b") is not None:
                self.bold = def_rpr.get("b") == "1"
            if self.color is None and self.clr_scheme is not None and self.clr_map is not None:
                hx = _extract_solid_fill_hex(def_rpr, self.clr_scheme, self.clr_map)
                if hx:
                    self.color = hx


def _extract_placeholder_default_style(
    layout_root: LET._Element | None,
    master_root: LET._Element | None,
    ph_type: str,
    ph_idx: str | None,
    *,
    scale: float,
    clr_scheme: dict[str, str] | None = None,
    clr_map: dict[str, str] | None = None,
) -> tuple[int, bool, str | None, str | None]:
    """Resolve inherited `(font_sz_hundredths, bold, algn, fg_hex)` for a placeholder from layout
    and master styles.

    Two-pass lookup:
    1. Exact `(ph_type, ph_idx)` match on layout then master.
    2. Semantic `ph_type` match (ignoring `idx`) on layout then master — critical because standard
       Office masters number footer/date/sldNum placeholders differently (`idx=3` on master vs
       `idx=11` on layouts) (H3a).
    """
    found = _InheritedStyle(clr_scheme, clr_map)
    for exact_idx, roots in ((True, (layout_root, master_root)), (False, (master_root,))):
        if found.is_complete():
            break
        for root in roots:
            if root is None:
                continue
            for sp in root.findall(f".//{{{_NS_P}}}sp"):
                ph = sp.find(f".//{{{_NS_P}}}ph")
                if ph is None:
                    continue
                pt = (ph.get("type") or "obj").strip()
                pidx = ph.get("idx")
                if pt != ph_type:
                    continue
                if exact_idx and pidx != ph_idx:
                    continue
                found.read_shape(sp)

    if master_root is not None and not found.is_complete():
        tx_styles = master_root.find(f"{{{_NS_P}}}txStyles")
        if tx_styles is not None:
            st_tag = (
                "titleStyle"
                if ph_type in ("title", "ctrTitle")
                else ("bodyStyle" if ph_type in ("body", "obj", "subTitle") else "otherStyle")
            )
            st_el = tx_styles.find(f"{{{_NS_P}}}{st_tag}")
            if st_el is not None:
                lvl1 = st_el.find(f"{{{_NS_A}}}lvl1pPr")
                if lvl1 is not None:
                    found.read_master_level(lvl1)

    defaults = {
        "ctrTitle": (int(4400 * scale), True),
        "title": (int(3200 * scale), True),
        "subTitle": (int(2000 * scale), False),
        "body": (int(1600 * scale), False),
        "obj": (int(1600 * scale), False),
        "ftr": (int(1000 * scale), False),
        "dt": (int(1000 * scale), False),
        "sldNum": (int(1000 * scale), False),
    }
    def_sz, def_bold = defaults.get(ph_type, (int(1400 * scale), False))
    return (
        found.size if found.size is not None else def_sz,
        found.bold if found.bold is not None else def_bold,
        found.align,
        found.color,
    )


def _extract_placeholder_default_sz(
    layout_root: LET._Element | None,
    master_root: LET._Element | None,
    ph_type: str,
    ph_idx: str | None,
    *,
    scale: float,
) -> tuple[int, bool]:
    """Resolve inherited font size (hundredths of a pt) and bold flag for a placeholder from layout/master styles."""
    sz, bold, _, _ = _extract_placeholder_default_style(
        layout_root, master_root, ph_type, ph_idx, scale=scale
    )
    return sz, bold
