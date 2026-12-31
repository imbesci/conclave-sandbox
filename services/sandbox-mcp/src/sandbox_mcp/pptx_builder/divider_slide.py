from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset
from sandbox_mcp.pptx_builder.cover_slide import _title_color_on, _visible_accent
from sandbox_mcp.pptx_builder.footers import _free_footer_span
from sandbox_mcp.pptx_builder.logos import _add_logo
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import ensure_contrast


def build_section_divider_slide(
    *,
    section_num: int,
    heading: str,
    subtitle: str,
    watermark: str,
    theme: DeckTheme,
    logo: BrandLogoAsset | None = None,
    master_footer_boxes: tuple[tuple[int, int, int, int], ...] = (),
) -> tuple[str, list[tuple[str, str]]]:
    pen = SlidePen(theme)
    _add_divider_heading(pen, section_num, heading)
    _add_logo(pen, logo, is_cover=True)
    x = pen.margin + pen.emu(200_000)
    if subtitle:
        w = theme.slide_w - pen.margin - pen.emu(800_000)
        text = pen.note(subtitle, pen.pt(1500), theme.cover_sub, ln_spc_pct=125_000)
        pen.text("SecSub", Box(x, int(theme.slide_h * 0.62), w, pen.emu(900_000)), [text])
    footer = theme.footer_text or watermark
    if footer:
        y, h = int(theme.slide_h * 0.90), pen.emu(320_000)
        span = _free_footer_span(pen, x, theme.slide_w - pen.emu(600_000), y, h, master_footer_boxes)
        if span is not None:
            text = pen.note(footer, pen.pt(850), theme.cover_meta, align=span.align)
            pen.text("SecFooter", Box(span.x, y, span.w, h), [text])
    return pen.slide(theme.cover_bg)


def _add_divider_heading(pen: SlidePen, section_num: int, heading: str) -> None:
    theme, slide_h = pen.theme, pen.theme.slide_h
    accent, scheme = _visible_accent(theme, theme.cover_bg)
    pen.rect("SecLeftStripe", Box(0, 0, pen.emu(140_000), slide_h), accent, scheme)
    x = pen.margin + pen.emu(200_000)
    number_color = ensure_contrast(theme.accent, theme.cover_bg, 4.5)
    number = pen.heading(f"{section_num:02d}", pen.pt(4400), number_color)
    pen.text("SecNum", Box(x, int(slide_h * 0.27), pen.emu(2_000_000), pen.emu(700_000)), [number])
    w, h = theme.slide_w - pen.margin - pen.emu(600_000), int(slide_h * 0.19)
    size = pen.fit([heading], w, h, base=3400, least=2000, line=1.14, bold=True)
    title = pen.heading(heading, size, _title_color_on(theme), ln_spc_pct=112_000)
    pen.text("SecTitle", Box(x, int(slide_h * 0.39), w, h), [title])
    rule = Box(x, int(slide_h * 0.59), pen.emu(1_100_000), pen.emu(44_000))
    pen.rect("SecRule", rule, accent, scheme)
