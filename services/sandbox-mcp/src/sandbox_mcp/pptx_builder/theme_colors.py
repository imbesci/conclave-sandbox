from __future__ import annotations

import math
from typing import Any

from sandbox_mcp.pptx_builder.measures import SLIDE_H, SLIDE_W
from sandbox_mcp.pptx_builder.themes import DeckTheme, _clean_font_name
from sandbox_mcp.pptx_templates.colors import (
    blend_hex,
    contrast_ratio,
    ensure_contrast,
    harmonious_palette_colors,
    is_dark_color,
    normalize_hex,
    relative_luminance,
)


def _canvas_scale(theme: DeckTheme) -> float:
    """Proportional scale factor relative to standard 16:9 widescreen (`13.33" x 7.50"`).
    Yields `1.0` on standard PowerPoint 16:9 and `1.5` on 20" x 11.25" Canva/Google Slides exports."""
    return max(0.75, min(2.0, min(theme.slide_w / SLIDE_W, theme.slide_h / SLIDE_H)))


def _is_tinted(theme: DeckTheme) -> bool:
    """Whether the slides have a light color that is not quite white, so that cards and charts must stand out."""
    return not theme.is_dark and relative_luminance(theme.bg) < 0.86


def _sc(emu: int, s: float) -> int:
    return round(emu * s)


def _fs(sz_hundredths: int, s: float) -> int:
    return max(700, round((sz_hundredths * s) / 50.0) * 50)


def _safe_logo_width(val: Any, fallback: float = 1.35) -> float:
    if val is None or isinstance(val, bool):
        return fallback
    try:
        n = float(val)
    except (TypeError, ValueError):
        return fallback
    if not math.isfinite(n):
        return fallback
    return max(0.5, min(3.2, n))


def _chart_palette(
    chart_palette: tuple[str, ...] | None, ov, eff_bg, eff_primary, eff_accent, surface
) -> list[str]:
    explicit_pal = ov.get("chart_palette")
    if isinstance(explicit_pal, (list, tuple)) and explicit_pal:
        pal: list[str] = []
        for c in explicit_pal:
            hx = normalize_hex(c)
            if hx and hx not in pal and contrast_ratio(hx, eff_bg) >= 1.6:
                pal.append(hx)
        if len(pal) < 6:
            extra = harmonious_palette_colors(eff_accent, eff_primary, eff_bg, surface, seed=pal, count=6)
            for c in extra:
                if c not in pal:
                    pal.append(c)
    else:
        seed_pal: list[str] = []
        if isinstance(chart_palette, (list, tuple)):
            for c in chart_palette:
                hx = normalize_hex(c)
                if (
                    hx
                    and hx not in seed_pal
                    and contrast_ratio(hx, eff_bg) >= 2.1
                    and contrast_ratio(hx, surface) >= 2.1
                ):
                    seed_pal.append(hx)
        pal = list(
            harmonious_palette_colors(
                eff_accent,
                eff_primary,
                eff_bg,
                surface,
                seed=seed_pal,
                count=6,
            )
        )
    return pal


def _surface_and_text_colors(ov, eff_bg, eff_primary, bg_is_tinted):
    surface = normalize_hex(ov.get("surface")) or (
        blend_hex("FFFFFF", eff_bg, 0.10) if bg_is_tinted else blend_hex(eff_bg, eff_primary, 0.035)
    )
    border = normalize_hex(ov.get("border")) or blend_hex(eff_bg, eff_primary, 0.22 if bg_is_tinted else 0.14)
    title = normalize_hex(ov.get("title")) or ensure_contrast(eff_primary, eff_bg, 5.5)
    text = normalize_hex(ov.get("text")) or (
        blend_hex(eff_primary, "111827", 0.20) if bg_is_tinted else "1E293B"
    )
    return surface, border, title, text


def _muted_colors(ov, eff_bg, eff_accent, bg_is_tinted, surface, text):
    muted = normalize_hex(ov.get("muted")) or (blend_hex(text, eff_bg, 0.34) if bg_is_tinted else "64748B")
    footer = normalize_hex(ov.get("footer")) or (blend_hex(text, eff_bg, 0.44) if bg_is_tinted else "94A3B8")
    accent_soft = normalize_hex(ov.get("accent_soft")) or blend_hex(
        surface if bg_is_tinted else "FFFFFF", eff_accent, 0.12 if bg_is_tinted else 0.09
    )
    return muted, footer, accent_soft


def _header_and_cover_colors(ov, cover_bg, table_hdr_bg):
    table_hdr_fg = normalize_hex(ov.get("table_hdr_fg")) or (
        "FFFFFF"
        if contrast_ratio("FFFFFF", table_hdr_bg) >= contrast_ratio("0F172A", table_hdr_bg)
        else "0F172A"
    )
    table_hdr_fg = ensure_contrast(table_hdr_fg, table_hdr_bg, 4.5)
    cover_sub = normalize_hex(ov.get("cover_sub")) or ensure_contrast(
        blend_hex("FFFFFF", cover_bg, 0.20), cover_bg, 4.5
    )
    cover_meta = normalize_hex(ov.get("cover_meta")) or ensure_contrast(
        blend_hex("FFFFFF", cover_bg, 0.35), cover_bg, 3.5
    )
    return table_hdr_fg, cover_sub, cover_meta


def _dark_colors(ov: dict[str, Any], eff_bg: str, eff_primary: str, eff_accent: str) -> dict[str, str]:
    surface = normalize_hex(ov.get("surface")) or blend_hex(eff_bg, "FFFFFF", 0.06)
    border = normalize_hex(ov.get("border")) or blend_hex(eff_bg, "FFFFFF", 0.16)
    title = normalize_hex(ov.get("title")) or "F8FAFC"
    text = normalize_hex(ov.get("text")) or "E2E8F0"
    muted = normalize_hex(ov.get("muted")) or blend_hex(text, eff_bg, 0.35)
    footer = normalize_hex(ov.get("footer")) or blend_hex(text, eff_bg, 0.48)
    accent_soft = normalize_hex(ov.get("accent_soft")) or blend_hex(eff_bg, eff_accent, 0.18)
    cover_bg = normalize_hex(ov.get("cover_bg")) or blend_hex(eff_primary, "000000", 0.35)
    cover_panel = normalize_hex(ov.get("cover_panel")) or blend_hex(cover_bg, "FFFFFF", 0.08)
    table_hdr_bg = normalize_hex(ov.get("table_hdr_bg")) or blend_hex(eff_bg, eff_primary, 0.45)
    table_zebra = normalize_hex(ov.get("table_zebra")) or blend_hex(eff_bg, "FFFFFF", 0.04)
    table_total_bg = normalize_hex(ov.get("table_total_bg")) or blend_hex(eff_bg, eff_accent, 0.22)
    positive = normalize_hex(ov.get("positive")) or "34D399"
    negative = normalize_hex(ov.get("negative")) or "F87171"
    warning = normalize_hex(ov.get("warning")) or "FBBF24"
    return {
        "surface": surface,
        "border": border,
        "title": title,
        "text": text,
        "muted": muted,
        "footer": footer,
        "accent_soft": accent_soft,
        "cover_bg": cover_bg,
        "cover_panel": cover_panel,
        "table_hdr_bg": table_hdr_bg,
        "table_zebra": table_zebra,
        "table_total_bg": table_total_bg,
        "positive": positive,
        "negative": negative,
        "warning": warning,
    }


def _light_colors(
    ov: dict[str, Any], eff_bg: str, eff_primary: str, eff_accent: str, bg_is_tinted: bool
) -> dict[str, str]:
    surface, border, title, text = _surface_and_text_colors(ov, eff_bg, eff_primary, bg_is_tinted)
    muted, footer, accent_soft = _muted_colors(ov, eff_bg, eff_accent, bg_is_tinted, surface, text)
    cover_bg = normalize_hex(ov.get("cover_bg")) or (
        eff_primary if is_dark_color(eff_primary) else blend_hex(eff_primary, "0F172A", 0.65)
    )
    cover_panel = normalize_hex(ov.get("cover_panel")) or blend_hex(cover_bg, "FFFFFF", 0.10)
    table_hdr_bg = normalize_hex(ov.get("table_hdr_bg")) or eff_primary
    table_zebra = normalize_hex(ov.get("table_zebra")) or (
        blend_hex(surface, eff_bg, 0.30) if bg_is_tinted else blend_hex(eff_bg, eff_primary, 0.03)
    )
    table_total_bg = normalize_hex(ov.get("table_total_bg")) or blend_hex(
        surface if bg_is_tinted else eff_bg, eff_accent, 0.15 if bg_is_tinted else 0.10
    )
    positive = normalize_hex(ov.get("positive")) or ("1B6B46" if bg_is_tinted else "059669")
    negative = normalize_hex(ov.get("negative")) or ("A62626" if bg_is_tinted else "DC2626")
    warning = normalize_hex(ov.get("warning")) or ("B45309" if bg_is_tinted else "D97706")
    return {
        "surface": surface,
        "border": border,
        "title": title,
        "text": text,
        "muted": muted,
        "footer": footer,
        "accent_soft": accent_soft,
        "cover_bg": cover_bg,
        "cover_panel": cover_panel,
        "table_hdr_bg": table_hdr_bg,
        "table_zebra": table_zebra,
        "table_total_bg": table_total_bg,
        "positive": positive,
        "negative": negative,
        "warning": warning,
    }


def _synthesize_theme_from_colors(
    *,
    name: str,
    primary: str,
    accent: str,
    bg: str | None = None,
    is_dark: bool | None = None,
    heading_font: str = "Calibri",
    body_font: str = "Calibri",
    mono_font: str = "Consolas",
    chart_palette: tuple[str, ...] | None = None,
    overrides: dict[str, Any] | None = None,
    use_scheme_clr: bool = False,
    slide_w: int = SLIDE_W,
    slide_h: int = SLIDE_H,
) -> DeckTheme:
    """Derive a complete WCAG-verified corporate `DeckTheme` from core brand tokens."""
    ov = overrides or {}
    raw_bg = normalize_hex(bg or ov.get("bg") or ov.get("background"))
    if is_dark is None:
        is_dark = is_dark_color(raw_bg) if raw_bg else False
    eff_bg = raw_bg or ("0B1120" if is_dark else "FFFFFF")
    eff_dark = is_dark_color(eff_bg)

    eff_primary = normalize_hex(primary) or ("1E293B" if eff_dark else "0F172A")
    eff_accent = normalize_hex(accent) or ("38BDF8" if eff_dark else "2563EB")

    bg_is_tinted = (not eff_dark) and (relative_luminance(eff_bg) < 0.86)
    colors = (
        _dark_colors(ov, eff_bg, eff_primary, eff_accent)
        if eff_dark
        else _light_colors(ov, eff_bg, eff_primary, eff_accent, bg_is_tinted)
    )
    colors["title"] = ensure_contrast(colors["title"], eff_bg, 4.5)
    colors["title"] = ensure_contrast(colors["title"], colors["surface"], 4.5)
    colors["text"] = ensure_contrast(colors["text"], eff_bg, 4.5)
    colors["text"] = ensure_contrast(colors["text"], colors["surface"], 4.5)
    colors["muted"] = ensure_contrast(colors["muted"], eff_bg, 3.8 if bg_is_tinted else 3.0)
    colors["muted"] = ensure_contrast(colors["muted"], colors["surface"], 3.8 if bg_is_tinted else 3.0)
    colors["footer"] = ensure_contrast(colors["footer"], eff_bg, 3.8 if bg_is_tinted else 3.2)
    eff_accent = ensure_contrast(eff_accent, eff_bg, 2.8)
    eff_accent = ensure_contrast(eff_accent, colors["surface"], 2.8)
    table_hdr_fg, cover_sub, cover_meta = _header_and_cover_colors(
        ov, colors["cover_bg"], colors["table_hdr_bg"]
    )

    pal = _chart_palette(chart_palette, ov, eff_bg, eff_primary, eff_accent, colors["surface"])

    return DeckTheme(
        **colors,
        name=name,
        cover_sub=cover_sub,
        cover_meta=cover_meta,
        bg=eff_bg,
        accent=eff_accent,
        table_hdr_fg=table_hdr_fg,
        chart_palette=tuple(pal[:6]),
        is_dark=eff_dark,
        heading_font=_clean_font_name(heading_font),
        body_font=_clean_font_name(body_font),
        mono_font=_clean_font_name(mono_font, "Consolas"),
        brand_name=str(ov.get("brand_name") or ov.get("name") or "").strip()[:80],
        footer_text=str(
            ov.get("footer_text") or ov.get("confidentiality") or ov.get("disclaimer") or ""
        ).strip()[:140],
        use_scheme_clr=bool(use_scheme_clr),
        logo_position=str(ov.get("logo_position") or "top_right").strip().lower(),
        logo_width_in=_safe_logo_width(ov.get("logo_width_in"), 1.35),
        slide_w=slide_w,
        slide_h=slide_h,
    )
