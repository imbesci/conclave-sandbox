from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset
from sandbox_mcp.pptx_builder.logos import _add_logo
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import contrast_ratio, ensure_contrast


def build_cover_slide(
    *,
    title: str,
    subtitle: str,
    date_label: str,
    watermark: str,
    theme: DeckTheme,
    kicker: str = "EXECUTIVE PRESENTATION",
    logo: BrandLogoAsset | None = None,
    master_footer_boxes: tuple[tuple[int, int, int, int], ...] = (),
) -> tuple[str, list[tuple[str, str]]]:
    pen = SlidePen(theme)
    slide_h = theme.slide_h
    panel_x = theme.slide_w - int(theme.slide_w * 0.28)
    _add_cover_panel(pen, panel_x)
    _add_logo(pen, logo, is_cover=True)

    x = pen.margin + pen.emu(120_000)
    w = max(pen.emu(3_500_000), panel_x - pen.margin - pen.emu(300_000))
    kicker_color = ensure_contrast(theme.accent, theme.cover_bg, 4.5)
    kicker_text = pen.heading((theme.brand_name or kicker).upper(), pen.pt(1050), kicker_color)
    pen.text("CoverKicker", Box(x, int(slide_h * 0.19), w, pen.emu(300_000)), [kicker_text])

    title_box = Box(x, int(slide_h * 0.25), w, int(slide_h * 0.28))
    base = 3800 if len(title) <= 44 else 3200
    size = pen.fit([title], w, title_box.h, base=base, least=2200, line=1.14, bold=True)
    pen.text("CoverTitle", title_box, [pen.heading(title, size, _title_color_on(theme), ln_spc_pct=112_000)])
    rule_color, rule_scheme = _visible_accent(theme, theme.cover_bg)
    rule = Box(x, int(slide_h * 0.55), pen.emu(1_100_000), pen.emu(48_000))
    pen.rect("CoverRule", rule, rule_color, rule_scheme)

    subtitle_text = pen.note(
        subtitle or "Investment Committee Briefing", pen.pt(1600), theme.cover_sub, ln_spc_pct=128_000
    )
    pen.text("CoverSubtitle", Box(x, int(slide_h * 0.58), w, int(slide_h * 0.16)), [subtitle_text])
    pen.text(
        "CoverMeta",
        _free_meta_box(pen, Box(x, int(slide_h * 0.84), w, pen.emu(600_000)), master_footer_boxes),
        [
            pen.heading(date_label, pen.pt(1100), theme.cover_sub, spc_aft=pen.pt(250)),
            pen.note(theme.footer_text or watermark, pen.pt(850), theme.cover_meta),
        ],
    )
    return pen.slide(theme.cover_bg)


def _title_color_on(theme: DeckTheme) -> str:
    light, dark = "FFFFFF", "0F172A"
    is_light_better = contrast_ratio(light, theme.cover_bg) >= contrast_ratio(dark, theme.cover_bg)
    return light if is_light_better else dark


def _visible_accent(theme: DeckTheme, background: str) -> tuple[str, str | None]:
    """The accent color, changed where it would not be seen on this background."""
    color = ensure_contrast(theme.accent, background, 2.2)
    return color, "accent1" if color == theme.accent else None


def _add_cover_panel(pen: SlidePen, x: int) -> None:
    theme = pen.theme
    slide_w, slide_h = theme.slide_w, theme.slide_h
    accent, scheme = _visible_accent(theme, theme.cover_panel)
    pen.rect("CoverPanel", Box(x, 0, slide_w - x, slide_h), theme.cover_panel)
    pen.rect("CoverAccentStripe", Box(x, 0, pen.emu(72_000), slide_h), accent, scheme)
    side = pen.emu(1_200_000)
    pen.rect("CoverAccentCorner", Box(slide_w - side, slide_h - side, side, side), accent, scheme)
    inner = pen.emu(1_120_000)
    pen.rect("CoverAccentMask", Box(slide_w - inner, slide_h - inner, side, side), theme.cover_panel)


def _free_meta_box(pen: SlidePen, box: Box, footer_boxes: tuple[tuple[int, int, int, int], ...]) -> Box:
    """Move the date up where the template has a footer in its place."""
    pad = pen.emu(120_000)
    for x, y, w, h in footer_boxes:
        is_beside = box.x >= x + w + pad or box.x + box.w <= x - pad
        is_above_or_below = box.y >= y + h + pad or box.bottom <= y - pad
        if not is_beside and not is_above_or_below:
            higher = max(int(pen.theme.slide_h * 0.74), y - box.h - pad)
            box = box._replace(y=min(box.y, higher))
    return box
