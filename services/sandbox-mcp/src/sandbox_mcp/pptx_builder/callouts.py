from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from sandbox_mcp.pptx_builder.card_text import CardTone, _first_text
from sandbox_mcp.pptx_builder.colors import _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.icons import _icon_shapes
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen

_TONE_ICONS = {
    "positive": "check_circle",
    "good": "check_circle",
    "warning": "alert_triangle",
    "warn": "alert_triangle",
    "caution": "alert_triangle",
    "negative": "alert_circle",
    "risk": "alert_triangle",
    "alert": "alert_circle",
}


@dataclass(frozen=True)
class SlideCallout:
    title: str
    text: str
    tone: str | None
    icon: str | None


def _read_callout(raw: Any) -> SlideCallout:
    if not isinstance(raw, dict):
        return SlideCallout("Key Takeaway", str(raw).strip(), None, None)
    tone, icon = raw.get("tone"), raw.get("icon")
    if icon is False:
        icon = None
    elif isinstance(icon, str) and icon.strip():
        icon = icon.strip()
    else:
        icon = _TONE_ICONS.get(str(tone or "").strip().lower())
    return SlideCallout(_first_text(raw, ("title", "label")), _first_text(raw, ("text", "body")), tone, icon)


def _add_callout(pen: SlidePen, raw: Any, box: Box) -> None:
    callout = _read_callout(raw)
    if not callout.text:
        return
    tone = CardTone(_tone_color(pen.theme, callout.tone), _tone_scheme(pen.theme, callout.tone))
    pen.card("CalloutBg", box, radius=5000, fill=pen.theme.accent_soft)
    stripe_h = max(pen.emu(100_000), box.h - pen.emu(144_000))
    stripe = Box(box.x + pen.emu(36_000), box.y + pen.emu(72_000), pen.emu(52_000), stripe_h)
    pen.rect("CalloutStripe", stripe, tone.color, tone.scheme)
    text_x = box.x + pen.emu(105_000)
    if callout.icon:
        size = min(pen.emu(320_000), max(pen.emu(220_000), int(box.h * 0.44)))
        x, y = box.x + pen.emu(145_000), box.y + (box.h - size) // 2
        shapes = _icon_shapes(pen, "CalloutIcon", callout.icon, x, y, size, color=tone.icon_color(pen.theme))
        if shapes:
            pen.shapes.extend(shapes)
            text_x = x + size + pen.emu(95_000)
    line = f"**{callout.title}:** {callout.text}" if callout.title else callout.text
    text_w = box.x + box.w - text_x
    size = pen.fit(
        [line],
        max(400_000, text_w - pen.emu(240_000)),
        max(pen.emu(260_000), box.h - pen.emu(120_000)),
        base=1150,
        least=900,
        line=1.18,
    )
    pen.text(
        "CalloutText",
        Box(text_x, box.y, max(400_000, text_w), box.h),
        [pen.body(line, size, spacing=116_000)],
        insets=(pen.emu(95_000), pen.emu(60_000), pen.emu(145_000), pen.emu(60_000)),
        anchor="ctr",
    )
