from __future__ import annotations

import math
import re

_GRID = 24_000


_SCALE = 1_000.0


_KAPPA = 0.552284749831


_HEX_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


_VALID_SCHEME_CLRS = frozenset(
    {
        "bg1",
        "tx1",
        "bg2",
        "tx2",
        "accent1",
        "accent2",
        "accent3",
        "accent4",
        "accent5",
        "accent6",
        "hlink",
        "folHlink",
        "dk1",
        "lt1",
        "dk2",
        "lt2",
    }
)


_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f]")


def _pt(x: float, y: float) -> str:
    ix = max(0, min(_GRID, round(x * _SCALE)))
    iy = max(0, min(_GRID, round(y * _SCALE)))
    return f'<a:pt x="{ix}" y="{iy}"/>'


def _move(x: float, y: float) -> str:
    return f"<a:moveTo>{_pt(x, y)}</a:moveTo>"


def _line_to(x: float, y: float) -> str:
    return f"<a:lnTo>{_pt(x, y)}</a:lnTo>"


def _cubic_to(x1: float, y1: float, x2: float, y2: float, x: float, y: float) -> str:
    return f"<a:cubicBezTo>{_pt(x1, y1)}{_pt(x2, y2)}{_pt(x, y)}</a:cubicBezTo>"


def _seg(x1: float, y1: float, x2: float, y2: float) -> str:
    return _move(x1, y1) + _line_to(x2, y2)


def _poly(*pts: tuple[float, float], close: bool = False) -> str:
    if not pts:
        return ""
    out = [_move(pts[0][0], pts[0][1])]
    for x, y in pts[1:]:
        out.append(_line_to(x, y))
    if close:
        out.append("<a:close/>")
    return "".join(out)


def _circle(cx: float, cy: float, r: float) -> str:
    k = r * _KAPPA
    return (
        _move(cx + r, cy)
        + _cubic_to(cx + r, cy + k, cx + k, cy + r, cx, cy + r)
        + _cubic_to(cx - k, cy + r, cx - r, cy + k, cx - r, cy)
        + _cubic_to(cx - r, cy - k, cx - k, cy - r, cx, cy - r)
        + _cubic_to(cx + k, cy - r, cx + r, cy - k, cx + r, cy)
        + "<a:close/>"
    )


def _ellipse(cx: float, cy: float, rx: float, ry: float) -> str:
    kx = rx * _KAPPA
    ky = ry * _KAPPA
    return (
        _move(cx + rx, cy)
        + _cubic_to(cx + rx, cy + ky, cx + kx, cy + ry, cx, cy + ry)
        + _cubic_to(cx - kx, cy + ry, cx - rx, cy + ky, cx - rx, cy)
        + _cubic_to(cx - rx, cy - ky, cx - kx, cy - ry, cx, cy - ry)
        + _cubic_to(cx + kx, cy - ry, cx + rx, cy - ky, cx + rx, cy)
        + "<a:close/>"
    )


def _arc(cx: float, cy: float, r: float, deg_start: float, deg_end: float, steps: int = 8) -> str:
    """Smooth polyline/curve approximation of a circular arc (degrees, 0=right, 90=down)."""
    pts: list[tuple[float, float]] = []
    for i in range(steps + 1):
        ang = math.radians(deg_start + (deg_end - deg_start) * (i / steps))
        pts.append((cx + r * math.cos(ang), cy + r * math.sin(ang)))
    return _poly(*pts, close=False)


def _rrect(x: float, y: float, w: float, h: float, r: float = 2.0) -> str:
    r = min(r, w / 2.0, h / 2.0)
    if r <= 0.05:
        return _poly((x, y), (x + w, y), (x + w, y + h), (x, y + h), close=True)
    k = r * _KAPPA
    x2, y2 = x + w, y + h
    return (
        _move(x + r, y)
        + _line_to(x2 - r, y)
        + _cubic_to(x2 - r + k, y, x2, y + r - k, x2, y + r)
        + _line_to(x2, y2 - r)
        + _cubic_to(x2, y2 - r + k, x2 - r + k, y2, x2 - r, y2)
        + _line_to(x + r, y2)
        + _cubic_to(x + r - k, y2, x, y2 - r + k, x, y2 - r)
        + _line_to(x, y + r)
        + _cubic_to(x, y + r - k, x + r - k, y, x + r, y)
        + "<a:close/>"
    )
