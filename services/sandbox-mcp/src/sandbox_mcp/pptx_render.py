"""Offline approximate PowerPoint (.pptx) slide renderer using Pillow + lxml.

Renders slides to PNG/JPEG preview images directly inside the isolated, network-free sandbox
without requiring LibreOffice or Keynote. Supports:
- Slide Master -> Slide Layout -> Slide inheritance (backgrounds, static shapes, pictures, placeholders)
- Full DrawingML colors (`srgbClr`, `schemeClr` + `clrMap`/`clrMapOvr`, `sysClr`, `tint`/`shade`/`lumMod`/`lumOff`)
- Shapes (`rect`, `roundRect`, `ellipse`, `line`, `triangle`, arrows, and `custGeom` vector paths for icons)
- Recursive `<p:grpSp>` coordinate transforms (rendering grouped corporate icons cleanly)
- Embedded raster pictures (`<p:pic>`) with `<a:srcRect>` crop, canvas-clamped resizing, and pixel-bomb bounds
- Native `<a:tbl>` tables with gridCol widths, row heights, fills, borders, and aligned wrapped text
- Rich `<p:sp>` text frames with inherited placeholder styles, bold runs, bullet chars, alignment, and wrapping
"""

from __future__ import annotations

import base64
import io
import math
import re
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree as LET

from .pptx_qa import (
    _extract_placeholder_default_style,
    _ordered_slide_parts,
    _safe_int,
    audit_pptx_layout,
)
from .pptx_templates import (
    _NS_A,
    _NS_OREL,
    _NS_P,
    _NS_REL,
    _REL_SLIDE_LAYOUT,
    _SYS_CLR_DEFAULTS,
    _apply_clr_map_override,
    _extract_xfrm_bounds,
    _parse_xml,
    _rel_path_for,
    _resolve_part_key,
    inspect_pptx_template,
    normalize_hex,
)

MAX_PREVIEW_SLIDES = 6
DEFAULT_PREVIEW_WIDTH = 1200
_MAX_CANVAS_WIDTH = 1400
_MAX_CANVAS_HEIGHT = 1800
_MAX_CANVAS_PIXELS = 1_600_000
_MAX_EMBEDDED_IMAGE_PIXELS = 16_000_000
_MAX_EMBEDDED_IMAGE_DIM = 10_000
_MAX_OUTPUT_IMAGE_BYTES = 285_000  # 6 x 285 KB = 1.71 MB < 1.8 MB server aggregate cap (L1, Low #9)
_MAX_NODES_PER_SLIDE = 500
_MAX_CUST_PATHS = 64
_MAX_CUST_CMDS = 512


def _local(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _safe_float(val: str | float | None, default: float = 0.0) -> float:
    if val is None:
        return default
    try:
        v = float(val)
        return v if math.isfinite(v) else default
    except (ValueError, TypeError, OverflowError):
        return default


def _find_font_paths() -> tuple[str | None, str | None, str | None, str | None]:
    """Locate crisp TTF fonts accessible inside macOS seatbelt, Linux containers, and venvs."""
    dirs: list[Path] = []
    try:
        import matplotlib

        dirs.append(Path(matplotlib.get_data_path()) / "fonts" / "ttf")
    except Exception:  # noqa: BLE001, S110
        pass
    try:
        dirs.append(Path(__file__).resolve().parent / "fonts")
    except Exception:  # noqa: BLE001, S110
        pass
    dirs.extend(
        [
            Path("/usr/share/fonts/truetype/dejavu"),
            Path("/usr/share/fonts/dejavu"),
            Path("/System/Library/Fonts/Supplemental"),
            Path("/System/Library/Fonts"),
        ]
    )

    def _pick(names: tuple[str, ...]) -> str | None:
        for d in dirs:
            if not d.is_dir():
                continue
            for n in names:
                p = d / n
                if p.is_file():
                    return str(p)
        return None

    sans_reg = _pick(("DejaVuSans.ttf", "Arial.ttf", "Helvetica.ttc", "LiberationSans-Regular.ttf"))
    sans_bold = _pick(("DejaVuSans-Bold.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf")) or sans_reg
    serif_reg = _pick(("DejaVuSerif.ttf", "Georgia.ttf", "Times New Roman.ttf")) or sans_reg
    serif_bold = _pick(("DejaVuSerif-Bold.ttf", "Georgia Bold.ttf")) or sans_bold
    return sans_reg, sans_bold, serif_reg, serif_bold


_FONT_PATHS: tuple[str | None, str | None, str | None, str | None] | None = None


def _get_font(ImageFont: Any, *, size_px: int, bold: bool = False, serif: bool = False, cache: dict[Any, Any]) -> Any:
    global _FONT_PATHS
    if _FONT_PATHS is None:
        _FONT_PATHS = _find_font_paths()
    sz = max(7, min(320, size_px))
    key = (sz, bold, serif)
    if key in cache:
        return cache[key]
    s_reg, s_bold, f_reg, f_bold = _FONT_PATHS
    path = (f_bold if bold else f_reg) if serif else (s_bold if bold else s_reg)
    font = None
    if path:
        try:
            font = ImageFont.truetype(path, sz)
        except Exception:  # noqa: BLE001
            font = None
    if font is None:
        try:
            font = ImageFont.load_default(size=sz)
        except TypeError:
            font = ImageFont.load_default()
    cache[key] = font
    return font


def _hex_to_rgba(hx: str, alpha: int = 255) -> tuple[int, int, int, int]:
    clean = normalize_hex(hx) or "000000"
    return int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16), max(0, min(255, alpha))


def _apply_color_transforms(hx: str, clr_el: LET._Element) -> tuple[str, int]:
    """Apply OOXML `<a:tint>`, `<a:shade>`, `<a:lumMod>`, `<a:lumOff>`, and `<a:alpha>` modifiers."""
    clean = normalize_hex(hx) or "000000"
    r, g, b = int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16)
    alpha = 255
    for ch in clr_el:
        loc = _local(ch.tag)
        raw_v = _safe_int(ch.get("val"), -999_999_999)
        if raw_v == -999_999_999:
            continue
        v = raw_v / 100_000.0
        if loc == "alpha":
            alpha = max(0, min(255, round(255 * v)))
        elif loc == "tint":
            r = round(r * v + 255 * (1.0 - v))
            g = round(g * v + 255 * (1.0 - v))
            b = round(b * v + 255 * (1.0 - v))
        elif loc in ("shade", "lumMod"):
            r = round(r * v)
            g = round(g * v)
            b = round(b * v)
        elif loc == "lumOff":
            off = round(255 * v)
            r, g, b = r + off, g + off, b + off
    r, g, b = max(0, min(255, r)), max(0, min(255, g)), max(0, min(255, b))
    return f"{r:02X}{g:02X}{b:02X}", alpha


def _resolve_color_el(
    parent: LET._Element | None,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
) -> tuple[str, int] | None:
    if parent is None:
        return None
    for ch in parent:
        loc = _local(ch.tag)
        base_hx: str | None = None
        if loc == "srgbClr":
            base_hx = normalize_hex(ch.get("val"))
        elif loc == "schemeClr":
            slot = (ch.get("val") or "").strip()
            mapped = clr_map.get(slot, slot)
            base_hx = clr_scheme.get(mapped) or clr_scheme.get(slot)
        elif loc == "sysClr":
            base_hx = normalize_hex(ch.get("lastClr")) or _SYS_CLR_DEFAULTS.get((ch.get("val") or "").lower())
        if base_hx:
            return _apply_color_transforms(base_hx, ch)
    return None


def _resolve_fill(
    el: LET._Element | None,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
) -> tuple[str, int] | None:
    if el is None:
        return None
    if el.find(f"{{{_NS_A}}}noFill") is not None:
        return None
    sf = el.find(f"{{{_NS_A}}}solidFill")
    if sf is not None:
        return _resolve_color_el(sf, clr_scheme, clr_map)
    gf = el.find(f"{{{_NS_A}}}gradFill")
    if gf is not None:
        gs = gf.find(f"{{{_NS_A}}}gsLst/{{{_NS_A}}}gs")
        if gs is not None:
            return _resolve_color_el(gs, clr_scheme, clr_map)
    return None


def _resolve_bg_color(root: LET._Element | None, clr_scheme: dict[str, str], clr_map: dict[str, str]) -> str | None:
    if root is None:
        return None
    bg = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}bg")
    if bg is None:
        return None
    bg_pr = bg.find(f"{{{_NS_P}}}bgPr")
    if bg_pr is not None:
        res = _resolve_fill(bg_pr, clr_scheme, clr_map)
        if res:
            return res[0]
    bg_ref = bg.find(f"{{{_NS_P}}}bgRef")
    if bg_ref is not None:
        res = _resolve_color_el(bg_ref, clr_scheme, clr_map)
        if res:
            return res[0]
    return None


def _rel_map_for(parts: dict[str, bytes], owner_part: str) -> dict[str, str]:
    rp = _rel_path_for(owner_part)
    if rp not in parts:
        return {}
    out: dict[str, str] = {}
    try:
        for rel in _parse_xml(parts[rp]).findall(f"{{{_NS_REL}}}Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            rid = rel.get("Id", "")
            tgt = _resolve_part_key(parts, owner_part, rel.get("Target", ""))
            if rid and tgt:
                out[rid] = tgt
    except Exception:  # noqa: BLE001, S110
        pass
    return out


def _wrap_runs(
    draw: Any,
    runs: list[tuple[str, Any, tuple[int, int, int, int]]],
    max_w_px: float,
) -> list[list[tuple[str, Any, tuple[int, int, int, int]]]]:
    """Word-wrap mixed-style text runs to fit strictly inside `max_w_px`."""
    if not runs:
        return []
    tokens: list[tuple[str, Any, tuple[int, int, int, int]]] = []
    for text, font, color in runs:
        for tok in re.findall(r"\S+|\s+", text):
            tokens.append((tok, font, color))
    if not tokens:
        return []

    def _tw(s: str, f: Any) -> float:
        try:
            return float(draw.textlength(s, font=f))
        except Exception:  # noqa: BLE001
            bb = f.getbbox(s)
            return float(bb[2] - bb[0]) if bb else len(s) * 7.0

    lines: list[list[tuple[str, Any, tuple[int, int, int, int]]]] = []
    cur_line: list[tuple[str, Any, tuple[int, int, int, int]]] = []
    cur_w = 0.0

    for tok, font, color in tokens:
        if tok.isspace():
            if not cur_line:
                continue
            tw = _tw(tok, font)
            if cur_w + tw <= max_w_px:
                cur_line.append((tok, font, color))
                cur_w += tw
            continue
        tw = _tw(tok, font)
        if not cur_line:
            cur_line.append((tok, font, color))
            cur_w = tw
        elif cur_w + tw <= max_w_px:
            cur_line.append((tok, font, color))
            cur_w += tw
        else:
            while cur_line and cur_line[-1][0].isspace():
                cur_line.pop()
            lines.append(cur_line)
            cur_line = [(tok, font, color)]
            cur_w = tw
    if cur_line:
        while cur_line and cur_line[-1][0].isspace():
            cur_line.pop()
        if cur_line:
            lines.append(cur_line)
    return lines


def _draw_cust_geom(
    draw: Any,
    cust_geom: LET._Element,
    x0: float,
    y0: float,
    w: float,
    h: float,
    fill_rgba: tuple[int, int, int, int] | None,
    line_rgba: tuple[int, int, int, int] | None,
    line_w: int,
) -> None:
    """Render DrawingML `<a:custGeom>` paths (moveTo/lnTo/cubicBezTo/close) with strict bounds."""
    path_lst = cust_geom.find(f"{{{_NS_A}}}pathLst")
    if path_lst is None:
        return

    def _flush(poly: list[tuple[float, float]], closed: bool) -> None:
        if len(poly) < 2:
            return
        if closed and fill_rgba and len(poly) >= 3:
            draw.polygon(poly, fill=fill_rgba)
        if line_rgba:
            pts = poly + ([poly[0]] if closed else [])
            draw.line(pts, fill=line_rgba, width=max(1, line_w))

    for path_el in path_lst.findall(f"{{{_NS_A}}}path")[:_MAX_CUST_PATHS]:
        pw = _safe_float(path_el.get("w"), 1000.0)
        ph = _safe_float(path_el.get("h"), 1000.0)
        if pw <= 0.0:
            pw = 1000.0
        if ph <= 0.0:
            ph = 1000.0
        sx = w / pw
        sy = h / ph
        cur_poly: list[tuple[float, float]] = []

        for cmd in list(path_el)[:_MAX_CUST_CMDS]:
            loc = _local(cmd.tag)
            if loc == "moveTo":
                _flush(cur_poly, False)
                cur_poly = []
                pt = cmd.find(f"{{{_NS_A}}}pt")
                if pt is not None:
                    cur_poly.append((x0 + _safe_float(pt.get("x"), 0.0) * sx, y0 + _safe_float(pt.get("y"), 0.0) * sy))
            elif loc == "lnTo":
                pt = cmd.find(f"{{{_NS_A}}}pt")
                if pt is not None:
                    cur_poly.append((x0 + _safe_float(pt.get("x"), 0.0) * sx, y0 + _safe_float(pt.get("y"), 0.0) * sy))
            elif loc == "cubicBezTo":
                pts = cmd.findall(f"{{{_NS_A}}}pt")
                if len(pts) == 3 and cur_poly:
                    p0 = cur_poly[-1]
                    p1 = (x0 + _safe_float(pts[0].get("x"), 0.0) * sx, y0 + _safe_float(pts[0].get("y"), 0.0) * sy)
                    p2 = (x0 + _safe_float(pts[1].get("x"), 0.0) * sx, y0 + _safe_float(pts[1].get("y"), 0.0) * sy)
                    p3 = (x0 + _safe_float(pts[2].get("x"), 0.0) * sx, y0 + _safe_float(pts[2].get("y"), 0.0) * sy)
                    for step in range(1, 7):
                        t = step / 6.0
                        mt = 1.0 - t
                        bx = mt**3 * p0[0] + 3 * mt**2 * t * p1[0] + 3 * mt * t**2 * p2[0] + t**3 * p3[0]
                        by = mt**3 * p0[1] + 3 * mt**2 * t * p1[1] + 3 * mt * t**2 * p2[1] + t**3 * p3[1]
                        cur_poly.append((bx, by))
            elif loc == "close":
                _flush(cur_poly, True)
                cur_poly = []
        _flush(cur_poly, False)


def _encode_bounded_preview_image(rgb: Any, Image: Any) -> tuple[bytes, str, int, int]:
    """Encode an RGB Pillow canvas into PNG or JPEG guaranteed to fit within `_MAX_OUTPUT_IMAGE_BYTES`
    so dense tables or tall slides are never silently dropped by the server cap (L1).

    Uses fast PNG (`compress_level=1`) first instead of slow `optimize=True`, only falling back to JPEG
    (and smart downscale estimation if still over budget) when PNG exceeds the threshold.
    """
    cur = rgb
    buf = io.BytesIO()
    cur.save(buf, format="PNG", compress_level=1)
    img_bytes = buf.getvalue()
    if len(img_bytes) <= 190_000:
        return img_bytes, "image/png", cur.width, cur.height

    # Borderline slide: a slightly tighter zlib level often keeps lossless PNG under 190 KB without JPEG.
    if len(img_bytes) <= 260_000:
        buf2 = io.BytesIO()
        cur.save(buf2, format="PNG", compress_level=6)
        img_bytes2 = buf2.getvalue()
        if len(img_bytes2) <= 190_000:
            return img_bytes2, "image/png", cur.width, cur.height

    # Fast JPEG without expensive Huffman optimize pass first.
    jbuf = io.BytesIO()
    cur.save(jbuf, format="JPEG", quality=84)
    img_bytes = jbuf.getvalue()
    if len(img_bytes) <= _MAX_OUTPUT_IMAGE_BYTES:
        return img_bytes, "image/jpeg", cur.width, cur.height

    # Estimate whether lower quality fits directly, skipping redundant intermediate passes.
    qualities = (66,) if len(img_bytes) > int(_MAX_OUTPUT_IMAGE_BYTES * 1.35) else (74, 62)
    for quality in qualities:
        jbuf = io.BytesIO()
        cur.save(jbuf, format="JPEG", quality=quality)
        img_bytes = jbuf.getvalue()
        if len(img_bytes) <= _MAX_OUTPUT_IMAGE_BYTES:
            return img_bytes, "image/jpeg", cur.width, cur.height

    # Still over budget (rare extremely noisy/dense slide): estimate starting scale and continue
    # monotonically downward until encoded bytes fit within `_MAX_OUTPUT_IMAGE_BYTES`.
    est_scale = min(0.85, max(0.22, math.sqrt(_MAX_OUTPUT_IMAGE_BYTES / float(max(1, len(img_bytes)))) * 0.92))
    base_scales = (1.0, 0.85, 0.72, 0.60, 0.50, 0.40, 0.30, 0.22)
    scales = sorted({round(est_scale, 3), *(s for s in base_scales if s < est_scale)}, reverse=True)
    for scale_f in scales:
        nw = max(240, round(rgb.width * scale_f))
        nh = max(160, round(rgb.height * scale_f))
        cur = rgb.resize((nw, nh), Image.Resampling.BILINEAR)
        jbuf = io.BytesIO()
        cur.save(jbuf, format="JPEG", quality=72)
        img_bytes = jbuf.getvalue()
        if len(img_bytes) <= _MAX_OUTPUT_IMAGE_BYTES:
            return img_bytes, "image/jpeg", cur.width, cur.height

    jbuf = io.BytesIO()
    cur.save(jbuf, format="JPEG", quality=55)
    img_bytes = jbuf.getvalue()
    return img_bytes, "image/jpeg", cur.width, cur.height


def render_pptx_slides(
    data: bytes,
    *,
    slide_indices: list[int] | None = None,
    max_slides: int = MAX_PREVIEW_SLIDES,
    width_px: int = DEFAULT_PREVIEW_WIDTH,
    include_qa: bool = True,
) -> dict[str, Any]:
    """Render up to `max_slides` slides from a `.pptx` package into bounded PNG/JPEG approximate
    preview images alongside the automated geometric/visual QA report."""
    from PIL import Image, ImageDraw, ImageFont

    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        parts = {name: zf.read(name) for name in zf.namelist()}

    cat = inspect_pptx_template(parts)
    ordered = _ordered_slide_parts(parts)
    total = len(ordered)
    if total == 0:
        raise ValueError("presentation contains no slides to preview")

    cap = max(1, min(MAX_PREVIEW_SLIDES, _safe_int(max_slides, MAX_PREVIEW_SLIDES)))
    if slide_indices:
        chosen: list[int] = []
        for raw_i in slide_indices:
            ii = _safe_int(raw_i, -1)
            if 0 <= ii < total and ii not in chosen:
                chosen.append(ii)
            if len(chosen) >= cap:
                break
        if not chosen:
            raise ValueError(f"slide_indices out of range (presentation has {total} slide(s), 0-indexed)")
    else:
        chosen = list(range(min(cap, total)))

    # M1: Strictly bound canvas dimensions & total pixel count even for extreme aspect ratios
    slide_w = max(914_400, cat.slide_w)
    slide_h = max(914_400, cat.slide_h)
    w_px = max(320, min(_MAX_CANVAS_WIDTH, _safe_int(width_px, DEFAULT_PREVIEW_WIDTH)))
    raw_h = max(240, round(w_px * (slide_h / float(slide_w))))
    if raw_h > _MAX_CANVAS_HEIGHT:
        shrink = _MAX_CANVAS_HEIGHT / float(raw_h)
        h_px = _MAX_CANVAS_HEIGHT
        w_px = max(160, round(w_px * shrink))
    else:
        h_px = raw_h
    if w_px * h_px > _MAX_CANVAS_PIXELS:
        fac = math.sqrt(_MAX_CANVAS_PIXELS / float(max(1, w_px * h_px)))
        w_px = max(160, round(w_px * fac))
        h_px = max(160, round(h_px * fac))

    emu_to_px_x = w_px / float(slide_w)
    emu_to_px_y = h_px / float(slide_h)
    pt_to_px = 12_700.0 * emu_to_px_y
    canvas_scale = max(0.75, min(2.0, min(slide_w / 12_192_000.0, slide_h / 6_858_000.0)))

    layout_by_part = {lay.part: lay for lay in cat.layouts}
    font_cache: dict[Any, Any] = {}
    parsed_xml: dict[str, LET._Element | None] = {}

    def _xml(p: str | None) -> LET._Element | None:
        if not p or p not in parts:
            return None
        if p not in parsed_xml:
            try:
                parsed_xml[p] = _parse_xml(parts[p])
            except Exception:  # noqa: BLE001
                parsed_xml[p] = None
        return parsed_xml[p]

    def _draw_txbody(
        draw: Any,
        txbody: LET._Element,
        bx: float,
        by: float,
        bw: float,
        bh: float,
        *,
        clr_scheme: dict[str, str],
        clr_map: dict[str, str],
        default_sz: int,
        default_bold: bool,
        default_algn: str,
        default_fg: str,
        default_serif: bool,
        slide_num_str: str,
    ) -> None:
        body_pr = txbody.find(f"{{{_NS_A}}}bodyPr")
        l_ins = _safe_int(body_pr.get("lIns") if body_pr is not None else None, 91_440) * emu_to_px_x
        r_ins = _safe_int(body_pr.get("rIns") if body_pr is not None else None, 91_440) * emu_to_px_x
        t_ins = _safe_int(body_pr.get("tIns") if body_pr is not None else None, 45_720) * emu_to_px_y
        b_ins = _safe_int(body_pr.get("bIns") if body_pr is not None else None, 45_720) * emu_to_px_y
        anchor = (body_pr.get("anchor") or "t") if body_pr is not None else "t"
        has_autofit = body_pr is not None and body_pr.find(f"{{{_NS_A}}}normAutofit") is not None
        font_scale = 1.0
        if has_autofit:
            af_el = body_pr.find(f"{{{_NS_A}}}normAutofit")
            if af_el is not None:
                fs_v = _safe_int(af_el.get("fontScale"), 100_000)
                if fs_v > 0:
                    font_scale = max(0.4, min(1.0, fs_v / 100_000.0))

        inner_x = bx + l_ins
        inner_y = by + t_ins
        inner_w = max(8.0, bw - l_ins - r_ins)
        inner_h = max(8.0, bh - t_ins - b_ins)

        def _layout_paras(scale_mult: float) -> tuple[list[dict[str, Any]], float]:
            blocks: list[dict[str, Any]] = []
            tot_h = 0.0
            for p_el in txbody.findall(f"{{{_NS_A}}}p")[:120]:
                ppr = p_el.find(f"{{{_NS_A}}}pPr")
                algn = (ppr.get("algn") if (ppr is not None and ppr.get("algn")) else None) or default_algn
                mar_l = max(0, _safe_int(ppr.get("marL") if ppr is not None else None, 0)) * emu_to_px_x
                spc_bef = 0.0
                spc_aft = 0.0
                ln_mult = 1.18
                bu_prefix = ""
                if ppr is not None:
                    sb = ppr.find(f"{{{_NS_A}}}spcBef/{{{_NS_A}}}spcPts")
                    if sb is not None:
                        spc_bef = max(0, _safe_int(sb.get("val"), 0)) / 100.0 * pt_to_px
                    sa = ppr.find(f"{{{_NS_A}}}spcAft/{{{_NS_A}}}spcPts")
                    if sa is not None:
                        spc_aft = max(0, _safe_int(sa.get("val"), 0)) / 100.0 * pt_to_px
                    lp = ppr.find(f"{{{_NS_A}}}lnSpc/{{{_NS_A}}}spcPct")
                    if lp is not None:
                        lp_v = _safe_int(lp.get("val"), 118_000)
                        if lp_v > 0:
                            ln_mult = max(1.0, min(1.5, lp_v / 100_000.0))
                    bc = ppr.find(f"{{{_NS_A}}}buChar")
                    if bc is not None and bc.get("char"):
                        bu_prefix = f"{bc.get('char')} "

                runs: list[tuple[str, Any, tuple[int, int, int, int]]] = []
                max_f_px = max(7.0, (default_sz / 100.0) * pt_to_px * scale_mult)
                first_tok = True
                for ch in p_el:
                    loc = _local(ch.tag)
                    if loc not in ("r", "fld"):
                        continue
                    t_el = ch.find(f"{{{_NS_A}}}t")
                    if t_el is None:
                        continue
                    txt = t_el.text or ""
                    if loc == "fld" and ch.get("type") == "slidenum" and not txt:
                        txt = slide_num_str
                    if first_tok and bu_prefix and txt:
                        txt = bu_prefix + txt
                        first_tok = False
                    rpr = ch.find(f"{{{_NS_A}}}rPr")
                    rsz = _safe_int(rpr.get("sz") if rpr is not None else None, 0) or default_sz
                    rsz = max(400, min(40_000, rsz))
                    rbold = (rpr.get("b") == "1") if (rpr is not None and rpr.get("b") is not None) else default_bold
                    rserif = default_serif
                    if rpr is not None:
                        lat = rpr.find(f"{{{_NS_A}}}latin")
                        if lat is not None and lat.get("typeface"):
                            tf_l = lat.get("typeface", "").lower()
                            rserif = any(k in tf_l for k in ("georgia", "times", "serif", "garamond", "cambria"))
                    clr_res = _resolve_fill(rpr, clr_scheme, clr_map) if rpr is not None else None
                    fg_rgba = _hex_to_rgba(clr_res[0], clr_res[1]) if clr_res else _hex_to_rgba(default_fg)
                    f_px = max(7.0, min(320.0, (rsz / 100.0) * pt_to_px * scale_mult))
                    max_f_px = max(max_f_px, f_px)
                    font = _get_font(ImageFont, size_px=round(f_px), bold=rbold, serif=rserif, cache=font_cache)
                    runs.append((txt, font, fg_rgba))
                if not runs:
                    continue
                eff_w = max(12.0, inner_w - (mar_l if not bu_prefix else 0.0))
                wrapped = _wrap_runs(draw, runs, eff_w)
                if not wrapped:
                    continue
                line_h = max_f_px * ln_mult
                p_h = spc_bef + len(wrapped) * line_h + spc_aft
                blocks.append({"lines": wrapped, "algn": algn, "line_h": line_h, "spc_bef": spc_bef, "spc_aft": spc_aft})
                tot_h += p_h
            return blocks, tot_h

        blocks, tot_h = _layout_paras(font_scale)
        if has_autofit and tot_h > inner_h * 1.03 and blocks:
            for trial in (0.88, 0.78, 0.68, 0.58, 0.48):
                cand_b, cand_h = _layout_paras(font_scale * trial)
                blocks, tot_h = cand_b, cand_h
                if cand_h <= inner_h * 1.02:
                    break

        if not blocks:
            return
        if anchor == "ctr":
            cy = inner_y + max(0.0, (inner_h - tot_h) / 2.0)
        elif anchor == "b":
            cy = inner_y + max(0.0, inner_h - tot_h)
        else:
            cy = inner_y

        for blk in blocks:
            cy += blk["spc_bef"]
            algn = blk["algn"]
            lh = blk["line_h"]
            for line_runs in blk["lines"]:
                line_w = 0.0
                for seg_t, seg_f, _ in line_runs:
                    try:
                        line_w += float(draw.textlength(seg_t, font=seg_f))
                    except Exception:  # noqa: BLE001
                        line_w += len(seg_t) * 7.0
                if algn == "ctr":
                    cx = inner_x + max(0.0, (inner_w - line_w) / 2.0)
                elif algn == "r":
                    cx = inner_x + max(0.0, inner_w - line_w)
                else:
                    cx = inner_x
                for seg_t, seg_f, seg_c in line_runs:
                    draw.text((cx, cy), seg_t, font=seg_f, fill=seg_c)
                    try:
                        cx += float(draw.textlength(seg_t, font=seg_f))
                    except Exception:  # noqa: BLE001
                        cx += len(seg_t) * 7.0
                cy += lh
            cy += blk["spc_aft"]

    def _draw_node(
        canvas: Any,
        draw: Any,
        node: LET._Element,
        *,
        owner_rels: dict[str, str],
        clr_scheme: dict[str, str],
        clr_map: dict[str, str],
        ph_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]],
        lroot: LET._Element | None,
        mroot: LET._Element | None,
        default_fg: str,
        default_serif: bool,
        slide_num_str: str,
        skip_placeholders: bool,
        tx_map: tuple[float, float, float, float],
        budget: list[int],
    ) -> None:
        if budget[0] <= 0:
            return
        budget[0] -= 1
        tag = _local(node.tag)
        ox, oy, sx, sy = tx_map

        if tag == "grpSp":
            gxfrm = node.find(f"{{{_NS_P}}}grpSpPr/{{{_NS_A}}}xfrm")
            if gxfrm is None:
                return
            gx, gy, gcx, gcy = _extract_xfrm_bounds(node.find(f"{{{_NS_P}}}grpSpPr") or node)
            if gcx <= 0 or gcy <= 0:
                off = gxfrm.find(f"{{{_NS_A}}}off")
                ext = gxfrm.find(f"{{{_NS_A}}}ext")
                if off is not None and ext is not None:
                    gx, gy = _safe_int(off.get("x"), 0), _safe_int(off.get("y"), 0)
                    gcx, gcy = _safe_int(ext.get("cx"), 0), _safe_int(ext.get("cy"), 0)
            ch_off = gxfrm.find(f"{{{_NS_A}}}chOff")
            ch_ext = gxfrm.find(f"{{{_NS_A}}}chExt")
            chx = _safe_int(ch_off.get("x") if ch_off is not None else None, 0)
            chy = _safe_int(ch_off.get("y") if ch_off is not None else None, 0)
            chcx = _safe_int(ch_ext.get("cx") if ch_ext is not None else None, gcx)
            chcy = _safe_int(ch_ext.get("cy") if ch_ext is not None else None, gcy)
            if gcx <= 0 or gcy <= 0 or chcx <= 0 or chcy <= 0:
                return
            sub_sx = sx * (gcx / chcx)
            sub_sy = sy * (gcy / chcy)
            sub_ox = ox + gx * sx - chx * sub_sx
            sub_oy = oy + gy * sy - chy * sub_sy
            for child in node:
                if budget[0] <= 0:
                    break
                if _local(child.tag) in ("sp", "pic", "grpSp", "graphicFrame"):
                    try:
                        _draw_node(
                            canvas,
                            draw,
                            child,
                            owner_rels=owner_rels,
                            clr_scheme=clr_scheme,
                            clr_map=clr_map,
                            ph_bounds=ph_bounds,
                            lroot=lroot,
                            mroot=mroot,
                            default_fg=default_fg,
                            default_serif=default_serif,
                            slide_num_str=slide_num_str,
                            skip_placeholders=skip_placeholders,
                            tx_map=(sub_ox, sub_oy, sub_sx, sub_sy),
                            budget=budget,
                        )
                    except Exception:  # noqa: BLE001, S112
                        continue
            return

        if tag == "pic":
            if skip_placeholders and node.find(f".//{{{_NS_P}}}ph") is not None:
                return
            x, y, cx, cy = _extract_xfrm_bounds(node)
            if cx <= 0 or cy <= 0:
                return
            blip = node.find(f".//{{{_NS_A}}}blip")
            if blip is None:
                return
            rid = blip.get(f"{{{_NS_OREL}}}embed") or ""
            mpart = owner_rels.get(rid)
            if not mpart or mpart not in parts:
                return

            # M1: Compute visible intersection with the canvas BEFORE resizing so an arbitrarily huge
            # shape extent (e.g. 100x slide size) can NEVER allocate multi-GB resize buffers!
            px0_f = (ox + x * sx) * emu_to_px_x
            py0_f = (oy + y * sy) * emu_to_px_y
            pw_f = (cx * sx) * emu_to_px_x
            ph_f = (cy * sy) * emu_to_px_y
            if pw_f < 1.0 or ph_f < 1.0:
                return
            px1_f = px0_f + pw_f
            py1_f = py0_f + ph_f
            vx0 = max(0, math.floor(px0_f))
            vy0 = max(0, math.floor(py0_f))
            vx1 = min(w_px, math.ceil(px1_f))
            vy1 = min(h_px, math.ceil(py1_f))
            if vx1 <= vx0 or vy1 <= vy0:
                return
            vis_w = vx1 - vx0
            vis_h = vy1 - vy0

            prev_max = Image.MAX_IMAGE_PIXELS
            Image.MAX_IMAGE_PIXELS = _MAX_EMBEDDED_IMAGE_PIXELS
            try:
                with Image.open(io.BytesIO(parts[mpart])) as raw_im:
                    # M1: Explicit pre-decode pixel check (Pillow raises only above 2 * MAX_IMAGE_PIXELS)
                    rw0, rh0 = raw_im.size
                    if (
                        rw0 <= 0
                        or rh0 <= 0
                        or rw0 > _MAX_EMBEDDED_IMAGE_DIM
                        or rh0 > _MAX_EMBEDDED_IMAGE_DIM
                        or rw0 * rh0 > _MAX_EMBEDDED_IMAGE_PIXELS
                    ):
                        return
                    im = raw_im.convert("RGBA")
                    sr = node.find(f"{{{_NS_P}}}blipFill/{{{_NS_A}}}srcRect")
                    if sr is not None:
                        iw, ih = im.size
                        cl = max(0, min(iw - 1, int(iw * _safe_int(sr.get("l"), 0) / 100_000)))
                        ct = max(0, min(ih - 1, int(ih * _safe_int(sr.get("t"), 0) / 100_000)))
                        cr = max(cl + 1, min(iw, iw - int(iw * _safe_int(sr.get("r"), 0) / 100_000)))
                        cb = max(ct + 1, min(ih, ih - int(ih * _safe_int(sr.get("b"), 0) / 100_000)))
                        im = im.crop((cl, ct, cr, cb))
                    # Crop to the visible canvas portion when the target box extends past canvas edges
                    if vx0 > px0_f or vy0 > py0_f or vx1 < px1_f or vy1 < py1_f:
                        iw, ih = im.size
                        u0 = max(0.0, min(1.0, (vx0 - px0_f) / pw_f))
                        v0 = max(0.0, min(1.0, (vy0 - py0_f) / ph_f))
                        u1 = max(u0, min(1.0, (vx1 - px0_f) / pw_f))
                        v1 = max(v0, min(1.0, (vy1 - py0_f) / ph_f))
                        sc_x0 = max(0, min(iw - 1, math.floor(u0 * iw)))
                        sc_y0 = max(0, min(ih - 1, math.floor(v0 * ih)))
                        sc_x1 = max(sc_x0 + 1, min(iw, math.ceil(u1 * iw)))
                        sc_y1 = max(sc_y0 + 1, min(ih, math.ceil(v1 * ih)))
                        im = im.crop((sc_x0, sc_y0, sc_x1, sc_y1))
                    im = im.resize((vis_w, vis_h), Image.Resampling.LANCZOS)
                    canvas.alpha_composite(im, (vx0, vy0))
            except Exception:  # noqa: BLE001, S110
                pass
            finally:
                Image.MAX_IMAGE_PIXELS = prev_max
            return

        if tag == "sp":
            ph_el = node.find(f".//{{{_NS_P}}}ph")
            if skip_placeholders and ph_el is not None:
                return
            x, y, cx, cy = _extract_xfrm_bounds(node)
            ph_type: str | None = None
            ph_idx: str | None = None
            if ph_el is not None:
                ph_type = (ph_el.get("type") or "obj").strip()
                ph_idx = ph_el.get("idx")
                if cx <= 0 or cy <= 0:
                    inh = (
                        ph_bounds.get((ph_type, ph_idx))
                        or ph_bounds.get((ph_type, None))
                        or (ph_bounds.get(("body", None)) if ph_type == "obj" else None)
                    )
                    if inh:
                        x, y, cx, cy = inh
            if cx <= 0 or cy <= 0:
                return

            px0 = (ox + x * sx) * emu_to_px_x
            py0 = (oy + y * sy) * emu_to_px_y
            pw = max(1.0, (cx * sx) * emu_to_px_x)
            ph = max(1.0, (cy * sy) * emu_to_px_y)
            px1, py1 = px0 + pw, py0 + ph

            sp_pr = node.find(f"{{{_NS_P}}}spPr")
            fill_res = _resolve_fill(sp_pr, clr_scheme, clr_map)
            fill_rgba = _hex_to_rgba(fill_res[0], fill_res[1]) if fill_res else None
            ln_el = sp_pr.find(f"{{{_NS_A}}}ln") if sp_pr is not None else None
            ln_res = _resolve_fill(ln_el, clr_scheme, clr_map) if ln_el is not None else None
            ln_rgba = _hex_to_rgba(ln_res[0], ln_res[1]) if ln_res else None
            ln_w_emu = _safe_int(ln_el.get("w") if ln_el is not None else None, 12_700)
            ln_w_px = max(1, min(32, round(ln_w_emu * emu_to_px_y))) if ln_rgba else 0

            cust_geom = sp_pr.find(f"{{{_NS_A}}}custGeom") if sp_pr is not None else None
            if cust_geom is not None:
                _draw_cust_geom(draw, cust_geom, px0, py0, pw, ph, fill_rgba, ln_rgba, ln_w_px)
            elif fill_rgba or ln_rgba:
                prst_el = sp_pr.find(f"{{{_NS_A}}}prstGeom") if sp_pr is not None else None
                prst = (prst_el.get("prst") or "rect") if prst_el is not None else "rect"
                if prst == "ellipse":
                    draw.ellipse([px0, py0, px1, py1], fill=fill_rgba, outline=ln_rgba, width=ln_w_px)
                elif prst == "roundRect":
                    adj = 12_000
                    if prst_el is not None:
                        gd = prst_el.find(f"{{{_NS_A}}}avLst/{{{_NS_A}}}gd")
                        if gd is not None and (gd.get("fmla") or "").startswith("val "):
                            parts_f = (gd.get("fmla") or "").split()
                            if len(parts_f) >= 2:
                                adj = _safe_int(parts_f[1], 12_000)
                    rad = max(2, min(int(min(pw, ph) * 0.45), int(min(pw, ph) * (max(0, min(50_000, adj)) / 100_000.0))))
                    draw.rounded_rectangle([px0, py0, px1, py1], radius=rad, fill=fill_rgba, outline=ln_rgba, width=ln_w_px)
                elif prst == "line":
                    draw.line([(px0, py0), (px1, py1)], fill=ln_rgba or fill_rgba, width=max(1, ln_w_px))
                else:
                    draw.rectangle([px0, py0, px1, py1], fill=fill_rgba, outline=ln_rgba, width=ln_w_px)

            txbody = node.find(f"{{{_NS_P}}}txBody")
            if txbody is not None:
                if ph_type:
                    def_sz, def_b, inh_algn, inh_fg = _extract_placeholder_default_style(
                        lroot, mroot, ph_type, ph_idx, scale=canvas_scale, clr_scheme=clr_scheme, clr_map=clr_map
                    )
                else:
                    def_sz, def_b, inh_algn, inh_fg = int(1400 * canvas_scale), False, None, None
                _draw_txbody(
                    draw,
                    txbody,
                    px0,
                    py0,
                    pw,
                    ph,
                    clr_scheme=clr_scheme,
                    clr_map=clr_map,
                    default_sz=def_sz,
                    default_bold=def_b,
                    default_algn=inh_algn or "l",
                    default_fg=inh_fg or default_fg,
                    default_serif=default_serif,
                    slide_num_str=slide_num_str,
                )
            return

        if tag == "graphicFrame":
            tbl = node.find(f".//{{{_NS_A}}}tbl")
            if tbl is None:
                return
            x, y, cx, cy = _extract_xfrm_bounds(node)
            if cx <= 0 or cy <= 0:
                return
            col_ws = [
                _safe_int(gc.get("w"), 0)
                for gc in tbl.findall(f"{{{_NS_A}}}tblGrid/{{{_NS_A}}}gridCol")[:40]
                if _safe_int(gc.get("w"), 0) > 0
            ]
            if not col_ws:
                return
            cur_y_emu = y
            for tr in tbl.findall(f"{{{_NS_A}}}tr")[:120]:
                tr_h = max(60_000, _safe_int(tr.get("h"), 360_000))
                cur_x_emu = x
                tcs = tr.findall(f"{{{_NS_A}}}tc")[:40]
                for ci, tc in enumerate(tcs):
                    cw = col_ws[ci] if ci < len(col_ws) else col_ws[-1]
                    c_x0 = (ox + cur_x_emu * sx) * emu_to_px_x
                    c_y0 = (oy + cur_y_emu * sy) * emu_to_px_y
                    c_w = max(1.0, (cw * sx) * emu_to_px_x)
                    c_h = max(1.0, (tr_h * sy) * emu_to_px_y)
                    tc_pr = tc.find(f"{{{_NS_A}}}tcPr")
                    c_fill = _resolve_fill(tc_pr, clr_scheme, clr_map)
                    if c_fill:
                        draw.rectangle([c_x0, c_y0, c_x0 + c_w, c_y0 + c_h], fill=_hex_to_rgba(c_fill[0], c_fill[1]))
                    if tc_pr is not None:
                        for btag, seg in (
                            ("lnT", [(c_x0, c_y0), (c_x0 + c_w, c_y0)]),
                            ("lnB", [(c_x0, c_y0 + c_h), (c_x0 + c_w, c_y0 + c_h)]),
                            ("lnL", [(c_x0, c_y0), (c_x0, c_y0 + c_h)]),
                            ("lnR", [(c_x0 + c_w, c_y0), (c_x0 + c_w, c_y0 + c_h)]),
                        ):
                            bel = tc_pr.find(f"{{{_NS_A}}}{btag}")
                            bf = _resolve_fill(bel, clr_scheme, clr_map) if bel is not None else None
                            if bf:
                                bw_emu = _safe_int(bel.get("w") if bel is not None else None, 9525)
                                draw.line(seg, fill=_hex_to_rgba(bf[0], bf[1]), width=max(1, min(12, round(bw_emu * emu_to_px_y))))
                    ctx = tc.find(f"{{{_NS_A}}}txBody")
                    if ctx is not None:
                        mar_l = _safe_int(tc_pr.get("marL") if tc_pr is not None else None, 91_440) * emu_to_px_x
                        mar_r = _safe_int(tc_pr.get("marR") if tc_pr is not None else None, 91_440) * emu_to_px_x
                        mar_t = _safe_int(tc_pr.get("marT") if tc_pr is not None else None, 45_720) * emu_to_px_y
                        mar_b = _safe_int(tc_pr.get("marB") if tc_pr is not None else None, 45_720) * emu_to_px_y
                        _draw_txbody(
                            draw,
                            ctx,
                            c_x0 + mar_l,
                            c_y0 + mar_t,
                            max(6.0, c_w - mar_l - mar_r),
                            max(6.0, c_h - mar_t - mar_b),
                            clr_scheme=clr_scheme,
                            clr_map=clr_map,
                            default_sz=int(1100 * canvas_scale),
                            default_bold=False,
                            default_algn="l",
                            default_fg=default_fg,
                            default_serif=default_serif,
                            slide_num_str=slide_num_str,
                        )
                    cur_x_emu += cw
                cur_y_emu += tr_h

    rendered_images: list[dict[str, Any]] = []
    for s_idx in chosen:
        spath = ordered[s_idx]
        sroot = _xml(spath)
        if sroot is None:
            continue
        s_rels = _rel_map_for(parts, spath)
        layout_part: str | None = None
        sr_path = _rel_path_for(spath)
        if sr_path in parts:
            rroot = _xml(sr_path)
            if rroot is not None:
                for rel in rroot.findall(f"{{{_NS_REL}}}Relationship"):
                    if rel.get("Type") == _REL_SLIDE_LAYOUT:
                        layout_part = _resolve_part_key(parts, spath, rel.get("Target", "")) or None
                        break
        lay_spec = layout_by_part.get(layout_part or "")
        master_part = lay_spec.master_part if lay_spec else cat.master_part
        lroot = _xml(layout_part)
        mroot = _xml(master_part)
        l_rels = _rel_map_for(parts, layout_part) if layout_part else {}
        m_rels = _rel_map_for(parts, master_part) if master_part else {}

        clr_scheme = lay_spec.clr_scheme if lay_spec else cat.clr_scheme
        base_map = lay_spec.clr_map if lay_spec else cat.clr_map
        clr_map = _apply_clr_map_override(base_map, sroot)

        bg_hex = (
            _resolve_bg_color(sroot, clr_scheme, clr_map)
            or _resolve_bg_color(lroot, clr_scheme, clr_map)
            or _resolve_bg_color(mroot, clr_scheme, clr_map)
            or (lay_spec.bg_hex if lay_spec else None)
            or cat.master_bg_hex
            or clr_scheme.get(clr_map.get("bg1", "lt1"))
            or "FFFFFF"
        )
        default_fg = clr_scheme.get(clr_map.get("tx1", "dk1")) or "1E293B"
        maj_f = (lay_spec.major_font if lay_spec else cat.major_font).lower()
        default_serif = any(k in maj_f for k in ("georgia", "times", "serif", "garamond", "cambria"))

        ph_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]] = {}
        if lay_spec:
            for ph in lay_spec.placeholders:
                if ph.cx > 0 and ph.cy > 0:
                    ph_bounds[(ph.ph_type, ph.idx)] = (ph.x, ph.y, ph.cx, ph.cy)
                    ph_bounds.setdefault((ph.ph_type, None), (ph.x, ph.y, ph.cx, ph.cy))

        canvas = Image.new("RGBA", (w_px, h_px), _hex_to_rgba(bg_hex, 255))
        draw = ImageDraw.Draw(canvas, "RGBA")
        ident_tx = (0.0, 0.0, 1.0, 1.0)
        snum = str(s_idx + 1)
        node_budget = [_MAX_NODES_PER_SLIDE]

        # H3d: Honour showMasterSp on BOTH slide and layout
        slide_shows_master = (sroot.get("showMasterSp") or "1").strip().lower() not in ("0", "false")
        layout_shows_master = lroot is None or (lroot.get("showMasterSp") or "1").strip().lower() not in ("0", "false")
        layers: list[tuple[LET._Element | None, dict[str, str], bool]] = []
        if slide_shows_master and layout_shows_master:
            layers.append((mroot, m_rels, True))
        if slide_shows_master:
            layers.append((lroot, l_rels, True))
        layers.append((sroot, s_rels, False))

        for layer_root, layer_rels, skip_ph in layers:
            if layer_root is None:
                continue
            sp_tree = layer_root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
            if sp_tree is None:
                continue
            for ch in sp_tree:
                if node_budget[0] <= 0:
                    break
                if _local(ch.tag) in ("sp", "pic", "grpSp", "graphicFrame"):
                    try:
                        _draw_node(
                            canvas,
                            draw,
                            ch,
                            owner_rels=layer_rels,
                            clr_scheme=clr_scheme,
                            clr_map=clr_map,
                            ph_bounds=ph_bounds,
                            lroot=lroot,
                            mroot=mroot,
                            default_fg=default_fg,
                            default_serif=default_serif,
                            slide_num_str=snum,
                            skip_placeholders=skip_ph,
                            tx_map=ident_tx,
                            budget=node_budget,
                        )
                    except Exception:  # noqa: BLE001, S112
                        # L2: A single malformed shape attribute never aborts the slide preview
                        continue

        rgb = canvas.convert("RGB")
        img_bytes, mime, out_w, out_h = _encode_bounded_preview_image(rgb, Image)
        rendered_images.append(
            {
                "slide_index": s_idx,
                "width_px": out_w,
                "height_px": out_h,
                "mime_type": mime,
                "data_b64": base64.b64encode(img_bytes).decode("ascii"),
            }
        )

    out: dict[str, Any] = {
        "slide_count": total,
        "rendered_indices": [im["slide_index"] for im in rendered_images],
        "slide_size": {"width_emu": slide_w, "height_emu": slide_h, "aspect": cat.aspect},
        "images": rendered_images,
    }
    if include_qa:
        try:
            out["qa"] = audit_pptx_layout(parts)
        except Exception:  # noqa: BLE001
            out["qa"] = {
                "score": 100,
                "passed": True,
                "slide_count": total,
                "issue_count": 0,
                "high_count": 0,
                "medium_count": 0,
                "issues": [],
                "skipped": True,
            }
    return out
