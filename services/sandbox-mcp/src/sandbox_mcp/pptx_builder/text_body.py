from __future__ import annotations

from sandbox_mcp.pptx_builder.card_text import _text_lines
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen


def _add_text_body(pen: SlidePen, text: str, bullets: list[str], area: Box) -> None:
    """Add a card with nothing but text: as high as the text needs, in the middle of the area."""
    lines = _text_lines(text, bullets)
    if not lines:
        return
    text_w = area.w - pen.emu(560_000)
    size = pen.fit(
        lines,
        text_w,
        area.h - pen.emu(400_000),
        base=1400 if len(bullets) <= 4 else 1300,
        least=950,
        gap=8.0,
    )
    needed = pen.height(lines, text_w, size, after=800) + pen.emu(480_000)
    h = area.h
    if needed < int(area.h * 0.76):
        h = max(int(area.h * 0.56), min(area.h, needed + pen.emu(220_000)))
    box = area._replace(y=area.y + max(0, (area.h - h) // 2), h=h)
    paragraphs = [pen.body(text, size, after=pen.pt(1000), spacing=128_000)] if text else []
    paragraphs += pen.bullets(bullets, size, after=800, spacing=122_000)
    pen.card("ContentCard", box, radius=3200)
    pen.text(
        "ContentBody",
        box,
        paragraphs,
        insets=(pen.emu(240_000), pen.emu(200_000), pen.emu(240_000), pen.emu(180_000)),
    )
