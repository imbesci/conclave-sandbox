"""Offline corporate vector icon library emitting native OOXML DrawingML (<a:custGeom>) shapes.

All icons are defined on a 24x24 geometric grid scaled to 24,000 x 24,000 integer DrawingML units
for sub-pixel curve precision. Icons emit clean vector `<p:sp>` elements (optionally backed by a
rounded badge shape) that support both explicit RGB (`srgbClr`) and PowerPoint theme slot
(`schemeClr`) coloring so icons recolor cleanly with any corporate template.
"""

from __future__ import annotations

import html as html_mod
import math
import re
from dataclasses import dataclass
from typing import Any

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


@dataclass(frozen=True)
class IconDef:
    name: str
    category: str
    strokes: tuple[str, ...]
    fills: tuple[str, ...] = ()


def _ic(name: str, category: str, *strokes: str, fills: tuple[str, ...] = ()) -> tuple[str, IconDef]:
    return name, IconDef(name=name, category=category, strokes=strokes, fills=fills)


ICON_CATALOG: dict[str, IconDef] = dict(
    [
        _ic(
            "dollar",
            "finance",
            _seg(12, 2, 12, 22),
            _move(17, 6)
            + _cubic_to(17, 4, 14.8, 3.5, 12, 3.5)
            + _cubic_to(9, 3.5, 7, 5, 7, 7.5)
            + _cubic_to(7, 10, 9.5, 11, 12.5, 11.8)
            + _cubic_to(15.5, 12.6, 17.5, 13.8, 17.5, 16.5)
            + _cubic_to(17.5, 19.2, 15, 20.5, 12, 20.5)
            + _cubic_to(9, 20.5, 7, 19.2, 6.5, 17.5),
        ),
        _ic(
            "euro",
            "finance",
            _arc(14, 12, 7.5, 130, 230, 8),
            _arc(14, 12, 7.5, 230, 315, 6),
            _arc(14, 12, 7.5, 45, 130, 6),
            _seg(4, 10, 15, 10),
            _seg(4, 14, 14, 14),
        ),
        _ic(
            "pound",
            "finance",
            _move(17, 7)
            + _cubic_to(17, 4.5, 15, 3, 12.5, 3)
            + _cubic_to(10, 3, 8.5, 4.8, 8.5, 7.5)
            + _line_to(8.5, 16.5)
            + _cubic_to(8.5, 18.5, 7.5, 20, 6, 20.5)
            + _line_to(18, 20.5),
            _seg(6, 12.5, 15, 12.5),
        ),
        _ic(
            "percent",
            "finance",
            _seg(19, 5, 5, 19),
            _circle(7.5, 7.5, 2.5),
            _circle(16.5, 16.5, 2.5),
        ),
        _ic(
            "trending_up",
            "finance",
            _poly((22, 7), (13.5, 15.5), (8.5, 10.5), (2, 17)),
            _poly((16, 7), (22, 7), (22, 13)),
        ),
        _ic(
            "trending_down",
            "finance",
            _poly((22, 17), (13.5, 8.5), (8.5, 13.5), (2, 7)),
            _poly((16, 17), (22, 17), (22, 11)),
        ),
        _ic(
            "bar_chart",
            "finance",
            _seg(3, 20, 21, 20),
            _rrect(5, 12, 3.5, 8, 0.8),
            _rrect(10.25, 7, 3.5, 13, 0.8),
            _rrect(15.5, 4, 3.5, 16, 0.8),
        ),
        _ic(
            "pie_chart",
            "finance",
            _circle(11.5, 12.5, 8.5),
            _poly((11.5, 4), (11.5, 12.5), (20, 12.5)),
            _poly((14, 2.5), (14, 10), (21.5, 10)),
        ),
        _ic(
            "line_chart",
            "finance",
            _poly((3, 3), (3, 21), (21, 21)),
            _poly((6, 16), (10.5, 11), (14.5, 14), (20, 7)),
        ),
        _ic(
            "activity",
            "finance",
            _poly((2, 12), (6, 12), (9, 4), (15, 20), (18, 12), (22, 12)),
        ),
        _ic(
            "wallet",
            "finance",
            _rrect(3, 6, 18, 14, 2.2),
            _poly((3, 9), (3, 5.5), (17, 4), (17, 6)),
            _rrect(15, 11, 6, 4, 1.2),
            fills=(_circle(17.5, 13, 0.9),),
        ),
        _ic(
            "bank",
            "finance",
            _poly((3, 9), (12, 3), (21, 9), close=True),
            _seg(3, 20, 21, 20),
            _seg(5, 17, 19, 17),
            _seg(6, 9, 6, 17),
            _seg(10, 9, 10, 17),
            _seg(14, 9, 14, 17),
            _seg(18, 9, 18, 17),
        ),
        _ic(
            "coins",
            "finance",
            _ellipse(9.5, 7, 6.5, 3),
            _move(3, 7)
            + _line_to(3, 13)
            + _cubic_to(3, 14.7, 5.9, 16, 9.5, 16)
            + _cubic_to(13.1, 16, 16, 14.7, 16, 13)
            + _line_to(16, 7),
            _ellipse(15, 13.5, 6, 2.8),
            _move(9, 16)
            + _line_to(9, 18.5)
            + _cubic_to(9, 20, 11.7, 21.2, 15, 21.2)
            + _cubic_to(18.3, 21.2, 21, 20, 21, 18.5)
            + _line_to(21, 13.5),
        ),
        _ic(
            "scale",
            "finance",
            _seg(12, 3, 12, 20),
            _seg(7, 20, 17, 20),
            _seg(4, 7, 20, 7),
            _poly((6, 7), (3.5, 13.5), (8.5, 13.5), close=True),
            _poly((18, 7), (15.5, 13.5), (20.5, 13.5), close=True),
        ),
        _ic(
            "calculator",
            "finance",
            _rrect(4, 2.5, 16, 19, 2.0),
            _rrect(7, 5.5, 10, 3.5, 0.8),
            _seg(7.5, 12.5, 9.5, 12.5),
            _seg(11, 12.5, 13, 12.5),
            _seg(14.5, 12.5, 16.5, 12.5),
            _seg(7.5, 16, 9.5, 16),
            _seg(11, 16, 13, 16),
            _seg(14.5, 16, 16.5, 16),
            _seg(7.5, 19, 13, 19),
            _seg(14.5, 19, 16.5, 19),
        ),
        _ic(
            "briefcase",
            "finance",
            _rrect(2.5, 7, 19, 13.5, 2.0),
            _poly((8.5, 7), (8.5, 4.5), (15.5, 4.5), (15.5, 7)),
            _seg(2.5, 12.5, 21.5, 12.5),
            _seg(12, 11.5, 12, 14),
        ),
        _ic(
            "credit_card",
            "finance",
            _rrect(2.5, 5, 19, 14, 2.0),
            _seg(2.5, 10, 21.5, 10),
            _seg(6, 15, 10, 15),
        ),
        _ic(
            "receipt",
            "finance",
            _poly(
                (5, 3),
                (19, 3),
                (19, 21),
                (16.5, 19),
                (14.25, 21),
                (12, 19),
                (9.75, 21),
                (7.5, 19),
                (5, 21),
                close=True,
            ),
            _seg(8.5, 8, 15.5, 8),
            _seg(8.5, 12, 15.5, 12),
            _seg(8.5, 15.5, 12.5, 15.5),
        ),
        _ic(
            "target",
            "strategy",
            _circle(12, 12, 9.5),
            _circle(12, 12, 5.5),
            _circle(12, 12, 1.8),
        ),
        _ic(
            "compass",
            "strategy",
            _circle(12, 12, 9.5),
            _poly((16, 8), (13.8, 13.8), (8, 16), (10.2, 10.2), close=True),
        ),
        _ic(
            "flag",
            "strategy",
            _seg(5, 21, 5, 3.5),
            _poly((5, 4), (19, 4), (16.5, 9), (19, 14), (5, 14)),
        ),
        _ic(
            "rocket",
            "strategy",
            _move(12, 2.5)
            + _cubic_to(17, 4.5, 19, 10, 17, 15.5)
            + _line_to(12, 18)
            + _line_to(7, 15.5)
            + _cubic_to(5, 10, 7, 4.5, 12, 2.5)
            + "<a:close/>",
            _circle(12, 9.5, 2.0),
            _poly((7, 13.5), (3.5, 16.5), (6.5, 18)),
            _poly((17, 13.5), (20.5, 16.5), (17.5, 18)),
            _poly((10, 18.5), (12, 22), (14, 18.5)),
        ),
        _ic(
            "layers",
            "strategy",
            _poly((12, 3), (21, 8), (12, 13), (3, 8), close=True),
            _poly((3, 12.5), (12, 17.5), (21, 12.5)),
            _poly((3, 16.5), (12, 21.5), (21, 16.5)),
        ),
        _ic(
            "grid",
            "strategy",
            _rrect(3, 3, 7.5, 7.5, 1.2),
            _rrect(13.5, 3, 7.5, 7.5, 1.2),
            _rrect(3, 13.5, 7.5, 7.5, 1.2),
            _rrect(13.5, 13.5, 7.5, 7.5, 1.2),
        ),
        _ic(
            "layout",
            "strategy",
            _rrect(3, 3, 18, 18, 2.0),
            _seg(3, 9, 21, 9),
            _seg(9.5, 9, 9.5, 21),
        ),
        _ic(
            "sliders",
            "strategy",
            _seg(4, 6, 20, 6),
            _seg(4, 12, 20, 12),
            _seg(4, 18, 20, 18),
            _circle(9, 6, 2.0),
            _circle(15, 12, 2.0),
            _circle(10, 18, 2.0),
        ),
        _ic(
            "lightbulb",
            "strategy",
            _move(9, 17) + _line_to(15, 17) + _move(9.5, 20.5) + _line_to(14.5, 20.5),
            _move(9, 14.5)
            + _cubic_to(6.2, 12.8, 5.5, 9.5, 6.5, 6.8)
            + _cubic_to(7.5, 4.2, 9.6, 2.8, 12, 2.8)
            + _cubic_to(14.4, 2.8, 16.5, 4.2, 17.5, 6.8)
            + _cubic_to(18.5, 9.5, 17.8, 12.8, 15, 14.5)
            + _line_to(15, 17)
            + _line_to(9, 17)
            + _line_to(9, 14.5)
            + "<a:close/>",
        ),
        _ic(
            "star",
            "strategy",
            _poly(
                (12, 2.5),
                (14.9, 8.4),
                (21.4, 9.3),
                (16.7, 13.9),
                (17.8, 20.4),
                (12, 17.3),
                (6.2, 20.4),
                (7.3, 13.9),
                (2.6, 9.3),
                (9.1, 8.4),
                close=True,
            ),
        ),
        _ic(
            "award",
            "strategy",
            _circle(12, 9, 6.0),
            _poly((8.5, 14), (7, 21.5), (12, 19), (17, 21.5), (15.5, 14)),
        ),
        _ic(
            "trophy",
            "strategy",
            _poly((7, 4), (17, 4), (17, 10.5), (15, 14), (9, 14), (7, 10.5), close=True),
            _poly((7, 6), (3.5, 6), (3.5, 9.5), (7, 11)),
            _poly((17, 6), (20.5, 6), (20.5, 9.5), (17, 11)),
            _seg(12, 14, 12, 19.5),
            _seg(7.5, 19.5, 16.5, 19.5),
        ),
        _ic(
            "diamond",
            "strategy",
            _poly((6, 4), (18, 4), (21.5, 9.5), (12, 20.5), (2.5, 9.5), close=True),
            _seg(2.5, 9.5, 21.5, 9.5),
            _poly((9, 4), (7.5, 9.5), (12, 20.5), (16.5, 9.5), (15, 4)),
        ),
        _ic(
            "bookmark",
            "strategy",
            _poly((6, 3), (18, 3), (18, 21), (12, 16.5), (6, 21), close=True),
        ),
        _ic(
            "sparkles",
            "strategy",
            _poly(
                (12, 2.5), (14, 9), (20.5, 11), (14, 13), (12, 19.5), (10, 13), (3.5, 11), (10, 9), close=True
            ),
            _seg(19, 3, 19, 6.5),
            _seg(17.25, 4.75, 20.75, 4.75),
            _seg(5, 17, 5, 20.5),
            _seg(3.25, 18.75, 6.75, 18.75),
        ),
        _ic(
            "gauge",
            "strategy",
            _arc(12, 14, 8.5, 165, 375, 12),
            _seg(12, 14, 16.5, 9.5),
            _circle(12, 14, 1.5),
        ),
        _ic(
            "users",
            "people",
            _circle(9, 7.5, 3.2),
            _move(2.5, 20)
            + _cubic_to(2.5, 15.8, 5.4, 13.5, 9, 13.5)
            + _cubic_to(12.6, 13.5, 15.5, 15.8, 15.5, 20),
            _circle(16.5, 8.5, 2.6),
            _move(16.5, 13.8) + _cubic_to(19.5, 14.2, 21.5, 16.2, 21.5, 20),
        ),
        _ic(
            "user",
            "people",
            _circle(12, 8, 4.0),
            _move(4, 20.5) + _cubic_to(4, 16, 7.5, 14, 12, 14) + _cubic_to(16.5, 14, 20, 16, 20, 20.5),
        ),
        _ic(
            "user_check",
            "people",
            _circle(9.5, 8, 3.5),
            _move(3, 20) + _cubic_to(3, 16, 5.8, 14, 9.5, 14) + _cubic_to(13.2, 14, 15.5, 16, 15.5, 20),
            _poly((16, 11.5), (18, 13.5), (21.5, 9)),
        ),
        _ic(
            "building",
            "people",
            _rrect(4, 3, 11, 18, 1.0),
            _poly((15, 9), (20, 9), (20, 21), (15, 21)),
            _seg(2.5, 21, 21.5, 21),
            _seg(7.5, 7, 9, 7),
            _seg(11, 7, 12.5, 7),
            _seg(7.5, 11, 9, 11),
            _seg(11, 11, 12.5, 11),
            _seg(7.5, 15, 9, 15),
            _seg(11, 15, 12.5, 15),
            _seg(9.5, 21, 9.5, 18),
        ),
        _ic(
            "globe",
            "people",
            _circle(12, 12, 9.5),
            _ellipse(12, 12, 4.2, 9.5),
            _seg(2.5, 12, 21.5, 12),
            _seg(4.2, 7.5, 19.8, 7.5),
            _seg(4.2, 16.5, 19.8, 16.5),
        ),
        _ic(
            "handshake",
            "people",
            _poly((2.5, 11), (6.5, 7), (11, 9.5), (14, 7), (21.5, 11)),
            _poly((2.5, 11), (6.5, 16.5), (12, 19), (17.5, 16.5), (21.5, 11)),
            _seg(9, 12, 15, 12),
            _seg(10, 15, 14, 15),
        ),
        _ic(
            "megaphone",
            "people",
            _poly((4, 10), (10, 10), (19, 5), (19, 17), (10, 14), (4, 14), close=True),
            _poly((6.5, 14), (8.5, 20), (11, 19), (9.5, 14)),
        ),
        _ic(
            "presentation",
            "people",
            _rrect(3, 3.5, 18, 12, 1.2),
            _seg(2, 3.5, 22, 3.5),
            _seg(12, 15.5, 12, 20.5),
            _seg(8, 20.5, 12, 17),
            _seg(16, 20.5, 12, 17),
            _poly((7, 12), (10, 9), (13, 11), (17, 7)),
        ),
        _ic(
            "calendar",
            "people",
            _rrect(3, 4.5, 18, 16.5, 2.0),
            _seg(3, 9.5, 21, 9.5),
            _seg(8, 2.5, 8, 6.5),
            _seg(16, 2.5, 16, 6.5),
            _seg(7.5, 13.5, 9.5, 13.5),
            _seg(11.5, 13.5, 13.5, 13.5),
            _seg(15.5, 13.5, 17, 13.5),
            _seg(7.5, 17, 9.5, 17),
            _seg(11.5, 17, 13.5, 17),
        ),
        _ic(
            "clock",
            "people",
            _circle(12, 12, 9.5),
            _poly((12, 6.5), (12, 12), (16, 14.5)),
        ),
        _ic(
            "mail",
            "people",
            _rrect(2.5, 5, 19, 14, 2.0),
            _poly((3.5, 6.5), (12, 13), (20.5, 6.5)),
        ),
        _ic(
            "phone",
            "people",
            _poly(
                (5, 3.5),
                (9, 3.5),
                (10.5, 8),
                (8, 10),
                (14, 16),
                (16, 13.5),
                (20.5, 15),
                (20.5, 19),
                (17.5, 20.5),
                (10, 17.5),
                (6.5, 14),
                (3.5, 6.5),
                close=True,
            ),
        ),
        _ic(
            "map_pin",
            "people",
            _move(12, 21.5)
            + _cubic_to(12, 21.5, 19, 15.2, 19, 9.8)
            + _cubic_to(19, 5.9, 15.9, 2.8, 12, 2.8)
            + _cubic_to(8.1, 2.8, 5, 5.9, 5, 9.8)
            + _cubic_to(5, 15.2, 12, 21.5, 12, 21.5)
            + "<a:close/>",
            _circle(12, 9.8, 2.8),
        ),
        _ic(
            "message",
            "people",
            _poly(
                (3.5, 4.5),
                (20.5, 4.5),
                (20.5, 16.5),
                (9, 16.5),
                (4.5, 20.5),
                (4.5, 16.5),
                (3.5, 16.5),
                close=True,
            ),
            _seg(7.5, 9, 16.5, 9),
            _seg(7.5, 12.5, 13.5, 12.5),
        ),
        _ic(
            "shield",
            "governance",
            _move(12, 2.5)
            + _line_to(19.5, 5.8)
            + _line_to(19.5, 11.8)
            + _cubic_to(19.5, 16.5, 16.2, 19.6, 12, 21.5)
            + _cubic_to(7.8, 19.6, 4.5, 16.5, 4.5, 11.8)
            + _line_to(4.5, 5.8)
            + "<a:close/>",
        ),
        _ic(
            "shield_check",
            "governance",
            _move(12, 2.5)
            + _line_to(19.5, 5.8)
            + _line_to(19.5, 11.8)
            + _cubic_to(19.5, 16.5, 16.2, 19.6, 12, 21.5)
            + _cubic_to(7.8, 19.6, 4.5, 16.5, 4.5, 11.8)
            + _line_to(4.5, 5.8)
            + "<a:close/>",
            _poly((8.5, 12), (11, 14.5), (16, 9.5)),
        ),
        _ic(
            "shield_alert",
            "governance",
            _move(12, 2.5)
            + _line_to(19.5, 5.8)
            + _line_to(19.5, 11.8)
            + _cubic_to(19.5, 16.5, 16.2, 19.6, 12, 21.5)
            + _cubic_to(7.8, 19.6, 4.5, 16.5, 4.5, 11.8)
            + _line_to(4.5, 5.8)
            + "<a:close/>",
            _seg(12, 8, 12, 13),
            fills=(_circle(12, 16.2, 0.9),),
        ),
        _ic(
            "lock",
            "governance",
            _rrect(4.5, 10.5, 15, 10.5, 2.0),
            _move(8, 10.5)
            + _line_to(8, 7.5)
            + _cubic_to(8, 4.8, 9.8, 3, 12, 3)
            + _cubic_to(14.2, 3, 16, 4.8, 16, 7.5)
            + _line_to(16, 10.5),
            fills=(_circle(12, 15.5, 1.3),),
        ),
        _ic(
            "unlock",
            "governance",
            _rrect(4.5, 10.5, 15, 10.5, 2.0),
            _move(8, 10.5)
            + _line_to(8, 7.5)
            + _cubic_to(8, 4.8, 9.8, 3, 12, 3)
            + _cubic_to(14, 3, 15.5, 4.2, 15.8, 6),
            fills=(_circle(12, 15.5, 1.3),),
        ),
        _ic(
            "key",
            "governance",
            _circle(8, 15.5, 4.5),
            _poly((11.2, 12.3), (20, 3.5), (21.5, 5), (18, 8.5), (19.8, 10.3)),
            _seg(15.5, 8, 17.5, 10),
        ),
        _ic(
            "alert_triangle",
            "governance",
            _poly((12, 3), (21.5, 20), (2.5, 20), close=True),
            _seg(12, 9.5, 12, 14.5),
            fills=(_circle(12, 17.2, 0.9),),
        ),
        _ic(
            "alert_circle",
            "governance",
            _circle(12, 12, 9.5),
            _seg(12, 7.5, 12, 13),
            fills=(_circle(12, 16.3, 0.9),),
        ),
        _ic(
            "check_circle",
            "governance",
            _circle(12, 12, 9.5),
            _poly((8, 12.2), (10.8, 15), (16.5, 9)),
        ),
        _ic(
            "x_circle",
            "governance",
            _circle(12, 12, 9.5),
            _seg(8.5, 8.5, 15.5, 15.5),
            _seg(15.5, 8.5, 8.5, 15.5),
        ),
        _ic(
            "info",
            "governance",
            _circle(12, 12, 9.5),
            _seg(12, 11, 12, 16.5),
            fills=(_circle(12, 7.8, 0.9),),
        ),
        _ic(
            "file_text",
            "governance",
            _poly((5, 3), (14.5, 3), (19, 7.5), (19, 21), (5, 21), close=True),
            _poly((14.5, 3), (14.5, 7.5), (19, 7.5)),
            _seg(8.5, 11.5, 15.5, 11.5),
            _seg(8.5, 15, 15.5, 15),
            _seg(8.5, 18, 13, 18),
        ),
        _ic(
            "clipboard_check",
            "governance",
            _rrect(4.5, 4.5, 15, 17, 1.8),
            _rrect(8.5, 2.5, 7, 3.5, 1.0),
            _poly((8.5, 13.5), (11, 16), (16, 10.5)),
        ),
        _ic(
            "gavel",
            "governance",
            _poly((13, 3.5), (18.5, 9), (15.5, 12), (10, 6.5), close=True),
            _seg(12.5, 9.5, 5, 17),
            _seg(3, 20.5, 15, 20.5),
        ),
        _ic(
            "eye",
            "governance",
            _move(2, 12)
            + _cubic_to(5, 6.5, 8.5, 5, 12, 5)
            + _cubic_to(15.5, 5, 19, 6.5, 22, 12)
            + _cubic_to(19, 17.5, 15.5, 19, 12, 19)
            + _cubic_to(8.5, 19, 5, 17.5, 2, 12)
            + "<a:close/>",
            _circle(12, 12, 3.0),
        ),
        _ic(
            "search",
            "governance",
            _circle(10.5, 10.5, 7.0),
            _seg(15.8, 15.8, 21, 21),
        ),
        _ic(
            "filter",
            "governance",
            _poly((3, 4), (21, 4), (14, 12.5), (14, 19.5), (10, 17.5), (10, 12.5), close=True),
        ),
        _ic(
            "cpu",
            "tech",
            _rrect(6, 6, 12, 12, 1.5),
            _rrect(9.5, 9.5, 5, 5, 0.5),
            _seg(9, 2.5, 9, 6),
            _seg(15, 2.5, 15, 6),
            _seg(9, 18, 9, 21.5),
            _seg(15, 18, 15, 21.5),
            _seg(2.5, 9, 6, 9),
            _seg(2.5, 15, 6, 15),
            _seg(18, 9, 21.5, 9),
            _seg(18, 15, 21.5, 15),
        ),
        _ic(
            "database",
            "tech",
            _ellipse(12, 5.5, 8, 2.8),
            _move(4, 5.5)
            + _line_to(4, 18.5)
            + _cubic_to(4, 20.1, 7.6, 21.3, 12, 21.3)
            + _cubic_to(16.4, 21.3, 20, 20.1, 20, 18.5)
            + _line_to(20, 5.5),
            _move(4, 12) + _cubic_to(4, 13.6, 7.6, 14.8, 12, 14.8) + _cubic_to(16.4, 14.8, 20, 13.6, 20, 12),
        ),
        _ic(
            "cloud",
            "tech",
            _move(6.5, 18.5)
            + _line_to(17.5, 18.5)
            + _cubic_to(20, 18.5, 21.5, 16.8, 21.5, 14.5)
            + _cubic_to(21.5, 12.3, 19.9, 10.6, 17.7, 10.4)
            + _cubic_to(17.1, 6.8, 14.2, 4.5, 10.8, 4.5)
            + _cubic_to(7.2, 4.5, 4.4, 7.2, 4.2, 10.8)
            + _cubic_to(2.8, 11.4, 2, 12.9, 2, 14.6)
            + _cubic_to(2, 16.9, 4, 18.5, 6.5, 18.5)
            + "<a:close/>",
        ),
        _ic(
            "server",
            "tech",
            _rrect(3, 3.5, 18, 7, 1.5),
            _rrect(3, 13.5, 18, 7, 1.5),
            _seg(11, 7, 17.5, 7),
            _seg(11, 17, 17.5, 17),
            fills=(_circle(6.8, 7, 0.9), _circle(6.8, 17, 0.9)),
        ),
        _ic(
            "code",
            "tech",
            _poly((8, 7), (3, 12), (8, 17)),
            _poly((16, 7), (21, 12), (16, 17)),
            _seg(13.5, 5, 10.5, 19),
        ),
        _ic(
            "cog",
            "tech",
            _circle(12, 12, 3.5),
            _circle(12, 12, 7.2),
            _seg(12, 2, 12, 4.8),
            _seg(12, 19.2, 12, 22),
            _seg(2, 12, 4.8, 12),
            _seg(19.2, 12, 22, 12),
            _seg(4.9, 4.9, 6.9, 6.9),
            _seg(17.1, 17.1, 19.1, 19.1),
            _seg(19.1, 4.9, 17.1, 6.9),
            _seg(6.9, 17.1, 4.9, 19.1),
        ),
        _ic(
            "wrench",
            "tech",
            _move(14.5, 6.5)
            + _line_to(17.5, 9.5)
            + _line_to(7.5, 19.5)
            + _cubic_to(6.2, 20.8, 4.2, 20.8, 3.5, 19.5)
            + _cubic_to(2.8, 18.2, 3.2, 16.8, 4.5, 15.5)
            + _line_to(14.5, 6.5)
            + "<a:close/>",
            _arc(17.5, 6.5, 4.0, 20, 250, 8),
        ),
        _ic(
            "zap",
            "tech",
            _poly((13, 2.5), (4.5, 13.5), (11.5, 13.5), (10.5, 21.5), (19.5, 10.5), (12.5, 10.5), close=True),
        ),
        _ic(
            "truck",
            "ops",
            _rrect(2, 6, 13, 10.5, 1.0),
            _poly((15, 9), (19.5, 9), (22, 12.5), (22, 16.5), (15, 16.5)),
            _circle(6.5, 18, 2.2),
            _circle(18, 18, 2.2),
        ),
        _ic(
            "package",
            "ops",
            _poly((12, 2.5), (20.5, 7.2), (20.5, 16.8), (12, 21.5), (3.5, 16.8), (3.5, 7.2), close=True),
            _poly((3.5, 7.2), (12, 12), (20.5, 7.2)),
            _seg(12, 12, 12, 21.5),
            _seg(7.8, 4.9, 16.2, 9.6),
        ),
        _ic(
            "factory",
            "ops",
            _poly((3, 20.5), (3, 9), (9, 13), (9, 9), (15, 13), (15, 5), (21, 5), (21, 20.5), close=True),
            _seg(7, 17, 9, 17),
            _seg(12, 17, 14, 17),
            _seg(17, 17, 19, 17),
        ),
        _ic(
            "leaf",
            "esg",
            _move(5, 20)
            + _cubic_to(5, 11, 10, 4.5, 20.5, 3.5)
            + _cubic_to(20, 14, 14, 19.5, 5, 20)
            + "<a:close/>",
            _move(4, 21) + _cubic_to(8, 16, 12, 12, 17, 8),
        ),
        _ic(
            "droplet",
            "esg",
            _move(12, 2.8)
            + _cubic_to(12, 2.8, 19, 10.5, 19, 14.8)
            + _cubic_to(19, 18.6, 15.9, 21.5, 12, 21.5)
            + _cubic_to(8.1, 21.5, 5, 18.6, 5, 14.8)
            + _cubic_to(5, 10.5, 12, 2.8, 12, 2.8)
            + "<a:close/>",
        ),
        _ic(
            "sun",
            "esg",
            _circle(12, 12, 4.5),
            _seg(12, 2, 12, 4.5),
            _seg(12, 19.5, 12, 22),
            _seg(2, 12, 4.5, 12),
            _seg(19.5, 12, 22, 12),
            _seg(5, 5, 6.8, 6.8),
            _seg(17.2, 17.2, 19, 19),
            _seg(19, 5, 17.2, 6.8),
            _seg(6.8, 17.2, 5, 19),
        ),
        _ic("arrow_up_right", "arrows", _seg(6, 18, 18, 6), _poly((9, 6), (18, 6), (18, 15))),
        _ic("arrow_down_right", "arrows", _seg(6, 6, 18, 18), _poly((18, 9), (18, 18), (9, 18))),
        _ic("arrow_right", "arrows", _seg(4, 12, 20, 12), _poly((13, 6), (20, 12), (13, 18))),
        _ic(
            "refresh",
            "arrows",
            _arc(12, 12, 7.5, -145, 145, 12),
            _poly((17, 4), (19.5, 7.5), (15.5, 8.5)),
        ),
        _ic("plus", "arrows", _seg(12, 5, 12, 19), _seg(5, 12, 19, 12)),
        _ic("minus", "arrows", _seg(5, 12, 19, 12)),
        _ic("check", "arrows", _poly((4.5, 12.5), (9.5, 17.5), (19.5, 6.5))),
        _ic(
            "link",
            "arrows",
            _move(10, 14)
            + _cubic_to(7.5, 16.5, 5, 16.5, 3.8, 15.2)
            + _cubic_to(2.5, 14, 2.5, 11.5, 5, 9)
            + _line_to(8, 6)
            + _cubic_to(10.5, 3.5, 13, 3.5, 14.2, 4.8),
            _move(14, 10)
            + _cubic_to(16.5, 7.5, 19, 7.5, 20.2, 8.8)
            + _cubic_to(21.5, 10, 21.5, 12.5, 19, 15)
            + _line_to(16, 18)
            + _cubic_to(13.5, 20.5, 11, 20.5, 9.8, 19.2),
            _seg(9.5, 14.5, 14.5, 9.5),
        ),
    ]
)

ICON_ALIASES: dict[str, str] = {
    "money": "dollar",
    "revenue": "dollar",
    "profit": "dollar",
    "ebitda": "dollar",
    "cash": "dollar",
    "currency": "dollar",
    "usd": "dollar",
    "cost": "dollar",
    "price": "dollar",
    "valuation": "dollar",
    "eur": "euro",
    "gbp": "pound",
    "margin": "percent",
    "rate": "percent",
    "yield": "percent",
    "ratio": "percent",
    "growth": "trending_up",
    "upside": "trending_up",
    "bullish": "trending_up",
    "increase": "trending_up",
    "decline": "trending_down",
    "downside": "trending_down",
    "bearish": "trending_down",
    "decrease": "trending_down",
    "chart": "bar_chart",
    "analytics": "bar_chart",
    "metrics": "bar_chart",
    "kpi": "gauge",
    "allocation": "pie_chart",
    "mix": "pie_chart",
    "share": "pie_chart",
    "trend": "line_chart",
    "pulse": "activity",
    "performance": "activity",
    "capital": "bank",
    "finance": "bank",
    "banking": "bank",
    "treasury": "bank",
    "funding": "coins",
    "liquidity": "coins",
    "debt": "scale",
    "leverage": "scale",
    "balance": "scale",
    "equity": "briefcase",
    "portfolio": "briefcase",
    "business": "briefcase",
    "corporate": "briefcase",
    "deal": "handshake",
    "partnership": "handshake",
    "merger": "handshake",
    "ma": "handshake",
    "payment": "credit_card",
    "invoice": "receipt",
    "expense": "receipt",
    "goal": "target",
    "objective": "target",
    "focus": "target",
    "strategy": "compass",
    "direction": "compass",
    "roadmap": "compass",
    "milestone": "flag",
    "launch": "rocket",
    "scale_up": "rocket",
    "acceleration": "rocket",
    "stack": "layers",
    "architecture": "layers",
    "platform": "layers",
    "matrix": "grid",
    "dashboard": "layout",
    "control": "sliders",
    "optimization": "sliders",
    "idea": "lightbulb",
    "insight": "lightbulb",
    "innovation": "lightbulb",
    "highlight": "star",
    "quality": "award",
    "excellence": "trophy",
    "winner": "trophy",
    "value": "diamond",
    "ai": "sparkles",
    "magic": "sparkles",
    "team": "users",
    "people": "users",
    "headcount": "users",
    "customers": "users",
    "clients": "users",
    "workforce": "users",
    "person": "user",
    "executive": "user",
    "hire": "user_check",
    "retention": "user_check",
    "company": "building",
    "enterprise": "building",
    "office": "building",
    "headquarters": "building",
    "real_estate": "building",
    "global": "globe",
    "international": "globe",
    "world": "globe",
    "market": "globe",
    "marketing": "megaphone",
    "announcement": "megaphone",
    "deck": "presentation",
    "slides": "presentation",
    "date": "calendar",
    "schedule": "calendar",
    "quarter": "calendar",
    "time": "clock",
    "timeline": "clock",
    "latency": "clock",
    "email": "mail",
    "contact": "mail",
    "call": "phone",
    "location": "map_pin",
    "region": "map_pin",
    "chat": "message",
    "feedback": "message",
    "security": "shield",
    "protection": "shield",
    "defense": "shield",
    "compliance": "shield_check",
    "verified": "shield_check",
    "governance": "shield_check",
    "audit": "clipboard_check",
    "checklist": "clipboard_check",
    "risk": "alert_triangle",
    "warning": "alert_triangle",
    "caution": "alert_triangle",
    "alert": "alert_circle",
    "issue": "alert_circle",
    "success": "check_circle",
    "approved": "check_circle",
    "complete": "check_circle",
    "error": "x_circle",
    "blocked": "x_circle",
    "rejected": "x_circle",
    "note": "info",
    "document": "file_text",
    "report": "file_text",
    "contract": "file_text",
    "policy": "file_text",
    "legal": "gavel",
    "regulatory": "gavel",
    "law": "gavel",
    "visibility": "eye",
    "monitoring": "eye",
    "oversight": "eye",
    "research": "search",
    "discovery": "search",
    "due_diligence": "search",
    "privacy": "lock",
    "access": "key",
    "tech": "cpu",
    "technology": "cpu",
    "compute": "cpu",
    "automation": "cpu",
    "data": "database",
    "storage": "database",
    "saas": "cloud",
    "infrastructure": "server",
    "engineering": "code",
    "software": "code",
    "operations": "cog",
    "ops": "cog",
    "process": "cog",
    "settings": "cog",
    "maintenance": "wrench",
    "build": "wrench",
    "speed": "zap",
    "efficiency": "zap",
    "energy": "zap",
    "bolt": "zap",
    "power": "zap",
    "logistics": "truck",
    "supply_chain": "truck",
    "delivery": "truck",
    "shipping": "truck",
    "product": "package",
    "inventory": "package",
    "manufacturing": "factory",
    "industrial": "factory",
    "esg": "leaf",
    "sustainability": "leaf",
    "green": "leaf",
    "climate": "leaf",
    "water": "droplet",
    "solar": "sun",
    "renewable": "sun",
    "up": "arrow_up_right",
    "down": "arrow_down_right",
    "next": "arrow_right",
    "cycle": "refresh",
    "sync": "refresh",
    "integration": "link",
}


def resolve_icon_name(name: str | None) -> str | None:
    """Resolve an icon name or semantic alias to a canonical `ICON_CATALOG` key, or None if unknown."""
    if not name or not isinstance(name, str):
        return None
    raw = re.sub(r"[^a-z0-9]+", "_", name.strip().lower()).strip("_")
    if not raw:
        return None
    if raw in ICON_CATALOG:
        return raw
    if raw in ICON_ALIASES:
        return ICON_ALIASES[raw]
    for tok in raw.split("_"):
        if tok in ICON_CATALOG:
            return tok
        if tok in ICON_ALIASES:
            return ICON_ALIASES[tok]
    return None


def list_icons() -> dict[str, list[str]]:
    """Return all built-in corporate icon names grouped by category."""
    grouped: dict[str, list[str]] = {}
    for key, ic in sorted(ICON_CATALOG.items()):
        grouped.setdefault(ic.category, []).append(key)
    return grouped


def _clr_xml(color: str) -> str:
    """Emit either `<a:schemeClr val="..."/>` (for `scheme:<slot>`) or `<a:srgbClr val="RRGGBB"/>`."""
    c = (color or "").strip()
    if c.lower().startswith("scheme:"):
        slot = c.split(":", 1)[1].strip()
        if slot in _VALID_SCHEME_CLRS:
            return f'<a:schemeClr val="{slot}"/>'
    h = c.lstrip("#").upper()
    if not _HEX_RE.fullmatch(h):
        h = "2563EB"
    return f'<a:srgbClr val="{h}"/>'


def _esc_attr(val: Any) -> str:
    return html_mod.escape(_XML_CTRL_RE.sub("", str(val if val is not None else "")), quote=True)


def render_icon_shapes(
    seq: Any,
    icon_name: str,
    x: int,
    y: int,
    size: int,
    *,
    color: str,
    badge_fill: str | None = None,
    badge_border: str | None = None,
    badge_shape: str = "roundRect",
    name_prefix: str = "Icon",
) -> list[str]:
    """Emit native DrawingML vector shape XML (`<p:sp>`) for a corporate icon at `(x, y, size, size)`.

    Returns an empty list if `icon_name` cannot be resolved.
    """
    canonical = resolve_icon_name(icon_name)
    if not canonical:
        return []
    ic = ICON_CATALOG[canonical]
    shapes: list[str] = []

    icon_x, icon_y, icon_sz = x, y, size
    if badge_fill:
        if badge_shape == "ellipse":
            geom = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        else:
            geom = '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 22000"/></a:avLst></a:prstGeom>'
        ln_xml = (
            f'<a:ln w="9525"><a:solidFill>{_clr_xml(badge_border)}</a:solidFill></a:ln>'
            if badge_border
            else "<a:ln><a:noFill/></a:ln>"
        )
        shapes.append(
            "<p:sp>"
            f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(f"{name_prefix}_Badge_{canonical}")}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr>"
            f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{size}" cy="{size}"/></a:xfrm>'
            f"{geom}<a:solidFill>{_clr_xml(badge_fill)}</a:solidFill>{ln_xml}"
            "</p:spPr>"
            '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
            "</p:sp>"
        )
        pad = int(size * 0.22)
        icon_x = x + pad
        icon_y = y + pad
        icon_sz = max(40_000, size - 2 * pad)

    clr = _clr_xml(color)
    stroke_w = max(12_700, min(38_100, int(icon_sz * 0.08)))

    if ic.strokes:
        path_elems = "".join(
            f'<a:path w="{_GRID}" h="{_GRID}" fill="none" stroke="1">{p}</a:path>' for p in ic.strokes
        )
        shapes.append(
            "<p:sp>"
            f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(f"{name_prefix}_{canonical}")}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr>"
            f'<a:xfrm><a:off x="{icon_x}" y="{icon_y}"/><a:ext cx="{icon_sz}" cy="{icon_sz}"/></a:xfrm>'
            '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
            f"<a:pathLst>{path_elems}</a:pathLst></a:custGeom>"
            "<a:noFill/>"
            f'<a:ln w="{stroke_w}" cap="rnd"><a:solidFill>{clr}</a:solidFill><a:round/></a:ln>'
            "</p:spPr>"
            '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
            "</p:sp>"
        )

    if ic.fills:
        fill_elems = "".join(
            f'<a:path w="{_GRID}" h="{_GRID}" fill="norm" stroke="0">{p}</a:path>' for p in ic.fills
        )
        shapes.append(
            "<p:sp>"
            f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(f"{name_prefix}_{canonical}_Fill")}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr>"
            f'<a:xfrm><a:off x="{icon_x}" y="{icon_y}"/><a:ext cx="{icon_sz}" cy="{icon_sz}"/></a:xfrm>'
            '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
            f"<a:pathLst>{fill_elems}</a:pathLst></a:custGeom>"
            f"<a:solidFill>{clr}</a:solidFill>"
            "<a:ln><a:noFill/></a:ln>"
            "</p:spPr>"
            '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
            "</p:sp>"
        )

    return shapes
