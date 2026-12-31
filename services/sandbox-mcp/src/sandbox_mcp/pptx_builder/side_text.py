"""The text beside a table, a chart or an image."""

from __future__ import annotations

from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen


def _side_paragraphs(
    pen: SlidePen,
    text: str,
    bullets: list[str],
    size: int,
    *,
    after: tuple[int, int],
    text_spacing: int = 122_000,
) -> list[str]:
    """`after` is the space after the text and after each bullet."""
    text_after, bullet_after = after
    found = [pen.body(text, size, after=pen.pt(text_after), spacing=text_spacing)] if text else []
    return found + pen.bullets(bullets, size, after=bullet_after)


def _add_side_panel(
    pen: SlidePen, names: tuple[str, str, str], title: str, text: str, bullets: list[str], size: int, box: Box
) -> None:
    """Add a card with a bar, a title and the text; `names` are those of the card, the bar and the text."""
    card_name, bar_name, text_name = names
    paragraphs = [
        pen.heading(title, pen.pt(1350), spc_aft=pen.pt(800)),
        *_side_paragraphs(pen, text, bullets, size, after=(700, 600)),
    ]
    bar_h = pen.emu(48_000)
    pen.card(card_name, box, radius=4000)
    bar = Box(box.x + pen.emu(95_000), box.y, max(100_000, box.w - pen.emu(190_000)), bar_h)
    pen.rect(bar_name, bar, pen.theme.accent, "accent1")
    pen.text(
        text_name,
        Box(box.x, box.y + bar_h, box.w, box.h - bar_h),
        paragraphs,
        insets=(pen.emu(165_000), pen.emu(145_000), pen.emu(155_000), pen.emu(125_000)),
    )
