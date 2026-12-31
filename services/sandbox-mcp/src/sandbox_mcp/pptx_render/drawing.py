from __future__ import annotations

import re
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_render.limits import _MAX_CUST_CMDS, _MAX_CUST_PATHS, _local, _safe_float
from sandbox_mcp.pptx_templates.package_paths import _parse_xml, _rel_path_for, _resolve_part_key
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_REL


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
    except Exception:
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
        except Exception:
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
                    cur_poly.append(
                        (x0 + _safe_float(pt.get("x"), 0.0) * sx, y0 + _safe_float(pt.get("y"), 0.0) * sy)
                    )
            elif loc == "lnTo":
                pt = cmd.find(f"{{{_NS_A}}}pt")
                if pt is not None:
                    cur_poly.append(
                        (x0 + _safe_float(pt.get("x"), 0.0) * sx, y0 + _safe_float(pt.get("y"), 0.0) * sy)
                    )
            elif loc == "cubicBezTo":
                pts = cmd.findall(f"{{{_NS_A}}}pt")
                if len(pts) == 3 and cur_poly:
                    p0 = cur_poly[-1]
                    p1 = (
                        x0 + _safe_float(pts[0].get("x"), 0.0) * sx,
                        y0 + _safe_float(pts[0].get("y"), 0.0) * sy,
                    )
                    p2 = (
                        x0 + _safe_float(pts[1].get("x"), 0.0) * sx,
                        y0 + _safe_float(pts[1].get("y"), 0.0) * sy,
                    )
                    p3 = (
                        x0 + _safe_float(pts[2].get("x"), 0.0) * sx,
                        y0 + _safe_float(pts[2].get("y"), 0.0) * sy,
                    )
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
