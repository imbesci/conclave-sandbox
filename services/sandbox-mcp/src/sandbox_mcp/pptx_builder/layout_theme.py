from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.theme_colors import _synthesize_theme_from_colors
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import contrast_ratio, is_dark_color
from sandbox_mcp.pptx_templates.layouts import LayoutSpec

_ACCENTS = ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")


def _effective_layout_theme(layout: LayoutSpec, theme: DeckTheme) -> DeckTheme:
    """Resolve effective slide theme from `layout`'s own slide master, `clrMapOvr`, and background (M5)."""
    layout_bg = layout.bg_hex or layout.resolve_scheme_hex("bg1")
    accent = layout.clr_scheme.get("accent1") if layout.clr_scheme else None
    uses_scheme = theme.use_scheme_clr
    has_other_look = (
        (layout_bg is not None and layout_bg != theme.bg)
        or (accent is not None and accent != theme.accent and uses_scheme)
        or (layout.major_font and layout.major_font != theme.heading_font and uses_scheme)
    )
    if not has_other_look:
        return theme
    background = layout_bg or theme.bg
    accents = tuple(layout.clr_scheme[name] for name in _ACCENTS if name in layout.clr_scheme)
    if is_dark_color(background):
        primary = accent or theme.accent
    else:
        primary = layout.resolve_scheme_hex("tx2") or layout.resolve_scheme_hex("tx1") or theme.table_hdr_bg
    return _synthesize_theme_from_colors(
        name=theme.name,
        primary=primary,
        accent=accent if accent and uses_scheme else theme.accent,
        bg=background,
        heading_font=layout.major_font if layout.major_font and uses_scheme else theme.heading_font,
        body_font=layout.minor_font if layout.minor_font and uses_scheme else theme.body_font,
        mono_font=theme.mono_font,
        chart_palette=accents if accents and uses_scheme else theme.chart_palette,
        overrides=_layout_text_colors(layout, theme, background),
        use_scheme_clr=uses_scheme,
        slide_w=theme.slide_w,
        slide_h=theme.slide_h,
    )


def _layout_text_colors(layout: LayoutSpec, theme: DeckTheme, background: str) -> dict[str, Any]:
    is_dark = is_dark_color(background)
    text = layout.resolve_scheme_hex("tx1")
    second_text = layout.resolve_scheme_hex("tx2")
    surface = layout.resolve_scheme_hex("bg2")
    overrides: dict[str, Any] = {
        "brand_name": theme.brand_name,
        "footer_text": theme.footer_text,
        "logo_position": theme.logo_position,
        "logo_width_in": theme.logo_width_in,
    }
    if text and contrast_ratio(text, background) >= 4.5:
        uses_second = is_dark and second_text and contrast_ratio(second_text, background) >= 4.5
        overrides["title"] = text
        overrides["text"] = second_text if uses_second else text
    if surface and surface != background and is_dark_color(surface) == is_dark:
        overrides["surface"] = surface
    return overrides
