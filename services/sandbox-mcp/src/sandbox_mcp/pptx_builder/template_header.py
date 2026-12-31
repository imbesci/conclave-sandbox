"""The title of a slide whose layout has no place for one."""

from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.text_fit import _estimate_wrapped_lines


def _add_own_header(pen: SlidePen, sec: dict[str, Any]) -> tuple[Box, int]:
    """Add the title and what goes with it. Returns the place of the title, and where the body can start."""
    theme, slide_h = pen.theme, pen.theme.slide_h
    x, w = pen.margin, theme.slide_w - 2 * pen.margin
    y = int(slide_h * 0.036)
    if sec["kicker"]:
        kicker = pen.heading(sec["kicker"].upper(), pen.pt(950), theme.accent, scheme_slot="accent1")
        pen.text("Kicker", Box(x, y, w, pen.emu(220_000)), [kicker])
        y += pen.emu(220_000) + pen.emu(35_000)
    title_box = _add_own_title(pen, sec["heading"], y, int(slide_h * (0.088 if sec["subtitle"] else 0.105)))
    y = title_box.bottom + pen.emu(35_000)
    if sec["subtitle"]:
        y += _add_own_subtitle(pen, sec["subtitle"], y) + pen.emu(65_000)
    else:
        y += pen.emu(55_000)
    rule_h, pill_h = pen.emu(14_000), pen.emu(36_000)
    pen.rect("HeaderRule", Box(x, y + (pill_h - rule_h) // 2, w, rule_h), theme.border)
    pen.rect("HeaderAccentPill", Box(x, y, pen.emu(720_000), pill_h), theme.accent, "accent1")
    return title_box, y + pill_h + pen.emu(145_000)


def _add_own_title(pen: SlidePen, heading: str, y: int, most_h: int) -> Box:
    w = pen.theme.slide_w - 2 * pen.margin
    base = 2350 if len(heading) <= 58 else 2050
    size = pen.fit([heading], w, most_h, base=base, least=1550, line=1.14, bold=True)
    lines = _estimate_wrapped_lines(heading, w, sz_hundredths=size, bold=True)
    needed = round(lines * (size / 100.0) * 1.18 * 12_700.0) + pen.emu(60_000)
    box = Box(pen.margin, y, w, min(most_h, max(pen.emu(420_000), needed)))
    pen.text("SlideTitle", box, [pen.heading(heading, size, ln_spc_pct=112_000)])
    return box


def _add_own_subtitle(pen: SlidePen, subtitle: str, y: int) -> int:
    w = pen.theme.slide_w - 2 * pen.margin
    most_h = pen.emu(340_000)
    size = pen.fit([subtitle], w, most_h, base=1200, least=950, line=1.18)
    lines = _estimate_wrapped_lines(subtitle, w, sz_hundredths=size)
    needed = round(lines * (size / 100.0) * 1.22 * 12_700.0) + pen.emu(40_000)
    h = min(most_h, max(pen.emu(240_000), needed))
    pen.text("SlideSubtitle", Box(pen.margin, y, w, h), [pen.note(subtitle, size)])
    return h
