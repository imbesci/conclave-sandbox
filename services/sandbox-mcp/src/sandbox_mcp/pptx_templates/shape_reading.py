from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_templates.colors import normalize_hex
from sandbox_mcp.pptx_templates.layouts import PlaceholderSpec
from sandbox_mcp.pptx_templates.package_paths import _SYS_CLR_DEFAULTS
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def _extract_solid_fill_hex(
    el: LET._Element | None,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
) -> str | None:
    if el is None:
        return None
    sf = el.find(f"{{{_NS_A}}}solidFill")
    if sf is None:
        return None
    srgb = sf.find(f"{{{_NS_A}}}srgbClr")
    if srgb is not None:
        return normalize_hex(srgb.get("val"))
    sch = sf.find(f"{{{_NS_A}}}schemeClr")
    if sch is not None:
        val = (sch.get("val") or "").strip()
        mapped = clr_map.get(val, val)
        return clr_scheme.get(mapped) or clr_scheme.get(val)
    sysc = sf.find(f"{{{_NS_A}}}sysClr")
    if sysc is not None:
        return normalize_hex(sysc.get("lastClr")) or _SYS_CLR_DEFAULTS.get((sysc.get("val") or "").lower())
    return None


def _extract_bg_hex(root: LET._Element, clr_scheme: dict[str, str], clr_map: dict[str, str]) -> str | None:
    bg = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}bg")
    if bg is None:
        return None
    bg_pr = bg.find(f"{{{_NS_P}}}bgPr")
    if bg_pr is not None:
        h = _extract_solid_fill_hex(bg_pr, clr_scheme, clr_map)
        if h:
            return h
    bg_ref = bg.find(f"{{{_NS_P}}}bgRef")
    if bg_ref is not None:
        srgb = bg_ref.find(f"{{{_NS_A}}}srgbClr")
        if srgb is not None:
            return normalize_hex(srgb.get("val"))
        sch = bg_ref.find(f"{{{_NS_A}}}schemeClr")
        if sch is not None:
            val = (sch.get("val") or "").strip()
            mapped = clr_map.get(val, val)
            return clr_scheme.get(mapped) or clr_scheme.get(val)
    return None


def _extract_xfrm_bounds(sp: LET._Element) -> tuple[int, int, int, int]:
    xfrm = sp.find(f"{{{_NS_P}}}spPr/{{{_NS_A}}}xfrm")
    if xfrm is None:
        xfrm = sp.find(f"{{{_NS_P}}}xfrm")
    if xfrm is None:
        return 0, 0, 0, 0
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return 0, 0, 0, 0
    try:
        return (
            int(off.get("x", "0")),
            int(off.get("y", "0")),
            int(ext.get("cx", "0")),
            int(ext.get("cy", "0")),
        )
    except ValueError:
        return 0, 0, 0, 0


def _extract_placeholders(
    root: LET._Element,
    master_ph_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]] | None = None,
) -> list[PlaceholderSpec]:
    out: list[PlaceholderSpec] = []
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return out
    for node in sp_tree:
        tag = node.tag
        if tag not in (f"{{{_NS_P}}}sp", f"{{{_NS_P}}}graphicFrame", f"{{{_NS_P}}}pic"):
            continue
        nv_pr = node.find(f".//{{{_NS_P}}}nvPr")
        if nv_pr is None:
            continue
        ph = nv_pr.find(f"{{{_NS_P}}}ph")
        if ph is None:
            continue
        ph_type = (ph.get("type") or "obj").strip()
        idx = ph.get("idx")
        cnv = node.find(f".//{{{_NS_P}}}cNvPr")
        name = ((cnv.get("name") or ph_type) if cnv is not None else ph_type).strip()[:64]
        x, y, cx, cy = _extract_xfrm_bounds(node)
        if (cx <= 0 or cy <= 0) and master_ph_bounds:
            inherited = (
                master_ph_bounds.get((ph_type, idx))
                or master_ph_bounds.get((ph_type, None))
                or (master_ph_bounds.get(("body", None)) if ph_type == "obj" else None)
            )
            if inherited:
                x, y, cx, cy = inherited
        out.append(PlaceholderSpec(ph_type=ph_type, idx=idx, name=name, x=x, y=y, cx=cx, cy=cy))
    return out


def _extract_pic_boxes(root: LET._Element) -> tuple[tuple[int, int, int, int], ...]:
    """Return `(x, y, cx, cy)` boxes for non-placeholder `<p:pic>` elements on a master or layout."""
    out: list[tuple[int, int, int, int]] = []
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return ()
    for pic in sp_tree.findall(f".//{{{_NS_P}}}pic"):
        if pic.find(f".//{{{_NS_P}}}ph") is not None:
            continue
        x, y, cx, cy = _extract_xfrm_bounds(pic)
        if cx > 0 and cy > 0:
            out.append((x, y, cx, cy))
    return tuple(out)


def _extract_footer_text_boxes(root: LET._Element, slide_h: int) -> tuple[tuple[int, int, int, int], ...]:
    """Return `(x, y, cx, cy)` boxes for non-placeholder static text shapes in the bottom band of a master/layout."""
    out: list[tuple[int, int, int, int]] = []
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return ()
    min_y = int(slide_h * 0.78)
    for sp in sp_tree.findall(f".//{{{_NS_P}}}sp"):
        if sp.find(f".//{{{_NS_P}}}ph") is not None:
            continue
        txt = "".join(t.text or "" for t in sp.findall(f".//{{{_NS_A}}}t")).strip()
        if not txt:
            continue
        x, y, cx, cy = _extract_xfrm_bounds(sp)
        if cx > 0 and cy > 0 and y >= min_y:
            out.append((x, y, cx, cy))
    return tuple(out)


def _infer_layout_role(
    layout_type: str,
    layout_name: str,
    phs: list[PlaceholderSpec],
    *,
    slide_w: int = 12_192_000,
    slide_h: int = 6_858_000,
) -> str:
    ltype = (layout_type or "").strip().lower()
    lname = (layout_name or "").strip().lower()
    ph_types = {p.ph_type for p in phs}
    text_phs = [p for p in phs if p.ph_type in ("body", "obj", "tbl", "chart")]
    pic_phs = [p for p in phs if p.ph_type == "pic"]
    content_phs = text_phs + pic_phs

    real_body_phs = [
        p
        for p in text_phs
        if (p.cx <= 0 or p.cy <= 0) or (p.cx >= int(slide_w * 0.25) and p.cy >= int(slide_h * 0.28))
    ]

    if (
        ltype in ("title", "ctrtitle")
        or "ctrTitle" in ph_types
        or any(k in lname for k in ("title slide", "cover", "front page"))
    ):
        return "cover"
    if ltype in ("sechead", "sechdr") or any(k in lname for k in ("section", "divider", "chapter")):
        return "section"
    if (
        ltype == "blank"
        or lname == "blank"
        or (not content_phs and "title" not in ph_types and "ctrTitle" not in ph_types)
    ):
        return "blank"
    if ltype in ("pictx", "txandmedia") or (pic_phs and len(text_phs) <= 1):
        return "picture"
    if (
        ltype in ("twoobj", "twotxtwoobj", "objtx", "txandobj", "objandtwoobj", "twoobjandobj")
        or len(real_body_phs) >= 2
    ) and (len(real_body_phs) >= 2 or any(k in lname for k in ("two", "2 col", "comparison", "split"))):
        return "two_column"
    if ltype == "titleonly" or ("title" in ph_types and not content_phs) or "title only" in lname:
        return "title_only"
    if ltype in ("obj", "tx", "chart", "tbl", "dgm", "chartandtx"):
        return "content"
    if "title" in ph_types and real_body_phs:
        title_p = next((p for p in phs if p.ph_type == "title"), None)
        if title_p is None or title_p.cx <= 0 or title_p.cx >= int(slide_w * 0.45):
            return "content"
    return "custom"


def _rects_overlap(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    if aw <= 0 or ah <= 0 or bw <= 0 or bh <= 0:
        return False
    return not (ax + aw <= bx or bx + bw <= ax or ay + ah <= by or by + bh <= ay)


def _compute_content_box(
    slide_w: int,
    slide_h: int,
    phs: list[PlaceholderSpec],
) -> tuple[int, int, int, int]:
    """Compute a safe `(x, y, w, h)` body region that avoids title (including side titles on Caption layouts, L5),
    logo, and footer placeholders."""
    margin_x = max(457_200, int(slide_w * 0.052))
    default_top = int(slide_h * 0.19)
    default_bot = int(slide_h * 0.90)

    title_boxes = [
        (p.x, p.y, p.cx, p.cy) for p in phs if p.ph_type in ("title", "ctrTitle") and p.cx > 0 and p.cy > 0
    ]

    content_phs = [
        p
        for p in phs
        if p.ph_type in ("body", "obj", "tbl", "chart", "pic")
        and p.cx >= int(slide_w * 0.20)
        and p.cy >= int(slide_h * 0.25)
    ]
    if content_phs:
        min_x = min(p.x for p in content_phs)
        min_y = min(p.y for p in content_phs)
        max_x = max(p.x + p.cx for p in content_phs)
        max_y = max(p.y + p.cy for p in content_phs)
        union_box = (
            max(0, min(min_x, slide_w - 1_000_000)),
            max(0, min(min_y, slide_h - 1_000_000)),
            min(slide_w - max(0, min_x), max(1_000_000, max_x - min_x)),
            min(slide_h - max(0, min_y), max(1_000_000, max_y - min_y)),
        )
        if title_boxes and any(_rects_overlap(union_box, tb) for tb in title_boxes):
            non_overlap = [
                p
                for p in content_phs
                if not any(_rects_overlap((p.x, p.y, p.cx, p.cy), tb) for tb in title_boxes)
            ]
            if non_overlap:
                best = max(non_overlap, key=lambda p: p.cx * p.cy)
                bx = max(0, min(best.x, slide_w - 1_000_000))
                by = max(0, min(best.y, slide_h - 1_000_000))
                return bx, by, min(slide_w - bx, best.cx), min(slide_h - by, best.cy)
        return union_box

    top = default_top
    for p in phs:
        if p.ph_type in ("title", "ctrTitle") and p.cy > 0 and p.y + p.cy < int(slide_h * 0.45):
            top = max(top, p.y + p.cy + int(slide_h * 0.025))
    bot = default_bot
    for p in phs:
        if p.ph_type in ("ftr", "dt", "sldNum") and p.y > int(slide_h * 0.78):
            bot = min(bot, p.y - int(slide_h * 0.02))
    if bot - top < int(slide_h * 0.35):
        top, bot = default_top, default_bot
    return margin_x, top, max(1_000_000, slide_w - 2 * margin_x), max(1_000_000, bot - top)


def _aspect_label(w: int, h: int) -> str:
    if h <= 0:
        return "16:9"
    ratio = w / h
    if abs(ratio - 16 / 9) < 0.04:
        return "16:9"
    if abs(ratio - 4 / 3) < 0.04:
        return "4:3"
    if abs(ratio - 16 / 10) < 0.04:
        return "16:10"
    return f"{w / 914_400:.2f}x{h / 914_400:.2f}in"
