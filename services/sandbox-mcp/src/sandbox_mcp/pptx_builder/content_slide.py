from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset, SlideAssets, SlideImageAsset
from sandbox_mcp.pptx_builder.logos import _add_logo
from sandbox_mcp.pptx_builder.sections import _normalize_section
from sandbox_mcp.pptx_builder.slide_body import _add_slide_body
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.themes import DeckTheme


def build_modern_content_slide(
    *,
    section: dict[str, Any],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    assets: SlideAssets | None = None,
    logo: BrandLogoAsset | None = None,
    slide_image: SlideImageAsset | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build one standalone content slide, returning `(slide_xml, [(rel_id, media_rel_target), ...])`."""
    sec = _normalize_section(section)
    pen = SlidePen(theme, assets)
    slide_h = theme.slide_h
    w = theme.slide_w - 2 * pen.margin
    pen.rect("TopAccent", Box(0, 0, theme.slide_w, pen.emu(54_000)), theme.accent, "accent1")
    reserved = _add_logo(pen, logo, is_cover=False)
    _add_header(pen, sec, w, max(pen.emu(2_500_000), w - reserved))
    top = int(slide_h * 0.190)
    body = Box(pen.margin, top, w, max(pen.emu(1_000_000), int(slide_h * 0.913) - top))
    _add_slide_body(pen, sec, body, slide_image)
    footer = theme.footer_text or (f"{deck_title}  ·  {watermark}" if watermark else deck_title)
    page = f"{slide_num} / {total_slides}" if total_slides > 0 else ""
    _add_footer(pen, footer, page, w)
    return pen.slide(sec["override_bg"] or theme.bg)


def _add_header(pen: SlidePen, sec: dict[str, Any], w: int, text_w: int) -> None:
    x, slide_h = pen.margin, pen.theme.slide_h
    rule_y = int(slide_h * 0.169)
    if sec["kicker"]:
        kicker = pen.heading(sec["kicker"].upper(), pen.pt(950), pen.theme.accent, scheme_slot="accent1")
        pen.text("Kicker", Box(x, int(slide_h * 0.024), text_w, pen.emu(210_000)), [kicker])
    title_y = int(slide_h * (0.052 if sec["kicker"] else 0.034))
    title_h = int(slide_h * (0.064 if sec["subtitle"] else 0.095))
    base = 2300 if len(sec["heading"]) <= 58 else 2000
    size = pen.fit([sec["heading"]], text_w, title_h, base=base, least=1550, line=1.12, bold=True)
    title_box = Box(x, title_y, text_w, title_h)
    pen.text(
        "SlideTitle",
        title_box,
        [pen.heading(sec["heading"], size)],
        anchor="t" if sec["subtitle"] else "ctr",
    )
    if sec["subtitle"]:
        y = max(int(slide_h * 0.116), title_box.bottom + pen.emu(25_000))
        h = max(pen.emu(280_000), rule_y - y - pen.emu(45_000))
        size = pen.fit([sec["subtitle"]], text_w, h, base=1200, least=950, line=1.16)
        pen.text("SlideSubtitle", Box(x, y, text_w, h), [pen.note(sec["subtitle"], size)])
    pen.rect("HeaderRule", Box(x, rule_y, w, pen.emu(12_700)), pen.theme.border)


def _add_footer(pen: SlidePen, footer: str, page: str, w: int) -> None:
    theme, x = pen.theme, pen.margin
    pen.rect("FooterRule", Box(x, int(theme.slide_h * 0.927), w, pen.emu(9_525)), theme.border)
    y, h, page_w = int(theme.slide_h * 0.935), pen.emu(260_000), pen.emu(1_400_000)
    left_box = Box(x, y, w - pen.emu(1_500_000), h)
    pen.text("FooterLeft", left_box, [pen.note(footer[:130], pen.pt(850), theme.footer)], anchor="ctr")
    if page:
        number = pen.heading(page, pen.pt(850), theme.muted, align="r")
        pen.text("FooterPage", Box(theme.slide_w - x - page_w, y, page_w, h), [number], anchor="ctr")
