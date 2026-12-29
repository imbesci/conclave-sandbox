"""Corporate & executive PowerPoint (.pptx) builder for Conclave sandbox deliverables.

Supports:
- Corporate PowerPoint template inheritance (Slide Masters, named Slide Layouts, native `<p:ph>`
  placeholders, extracted `<a:clrScheme>` / `<a:fontScheme>`, slide dimensions, and `<a:schemeClr>`
  theme color references) as well as shape-styled decks (e.g., Canva exports)
- Full custom Brand Kits (arbitrary brand colors with automatic WCAG contrast guarantees, custom
  heading/body typography, corporate logos for light & dark surfaces, custom footers) plus curated
  built-in presets (`institutional`, `midnight`, `forest`, `executive_slate`, `burgundy`, `warm_sand`, `cobalt_dark`)
- Offline native DrawingML vector icon library (`pptx_icons`) integrated into KPI cards, column cards,
  callout banners, `icon_grid` capability slides, and `process` / `timeline` slides
- Aspect-ratio-locked slide images, auto-proportioned native financial tables, anti-overflow font
  scaling, and 220-DPI deterministic matplotlib charts synchronized with the active corporate palette
"""

from __future__ import annotations

import atexit
import hashlib
import html as html_mod
import io
import math
import os
import re
import shutil
import tempfile
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from decimal import Decimal
from typing import Any

from .pptx_icons import render_icon_shapes, resolve_icon_name
from .pptx_templates import (
    HarvestedIcon,
    LayoutSpec,
    PlaceholderSpec,
    TemplateCatalog,
    blend_hex,
    clone_harvested_icon_xml,
    contrast_ratio,
    ensure_contrast,
    fit_image_box,
    is_dark_color,
    match_harvested_icon,
    normalize_hex,
    validate_font_bytes,
)

# Default 16:9 widescreen dimensions in EMU (1 inch = 914,400 EMU)
SLIDE_W = 12_192_000  # 13.333 in
SLIDE_H = 6_858_000   # 7.500 in
MARGIN_X = 640_000    # 0.70 in
CONTENT_W = SLIDE_W - 2 * MARGIN_X  # 10,912,000 (~11.93 in)

HEADER_RULE_Y = 1_160_000
BODY_TOP = 1_300_000
BODY_BOT = 6_260_000
BODY_H = BODY_BOT - BODY_TOP  # 4,960,000 (~5.42 in)
FOOTER_RULE_Y = 6_360_000
FOOTER_TEXT_Y = 6_410_000

_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f]")
_NUMERIC_CELL_RE = re.compile(
    r"^\s*[\+\-\(]?[\$€£¥]?\s*\d[\d,\.]*\s*(?:%|x|X|bps|bp|mm|m|M|b|B|k|K|bn|tn)?\)?\s*$"
)
_BOLD_SPAN_RE = re.compile(r"\*\*([^*]+)\*\*")


@dataclass(frozen=True)
class BrandLogoAsset:
    """Validated raster logo ready for deduplicated embedding across slides."""

    media_path: str  # e.g. "ppt/media/brand_logo.png"
    rel_target: str  # e.g. "../media/brand_logo.png"
    width_px: int
    height_px: int
    ext: str  # "png" | "jpeg"


@dataclass(frozen=True)
class SlideImageAsset:
    """Validated raster image resolved for a specific slide."""

    data: bytes
    width_px: int
    height_px: int
    ext: str  # "png" | "jpeg"
    caption: str = ""
    position: str = "right"  # "right" | "left" | "full" | "top"
    fit: str = "contain"  # "contain" | "cover"


@dataclass(frozen=True)
class DeckTheme:
    name: str
    cover_bg: str
    cover_panel: str
    cover_sub: str
    cover_meta: str
    bg: str
    surface: str
    border: str
    accent: str
    accent_soft: str
    title: str
    text: str
    muted: str
    footer: str
    table_hdr_bg: str
    table_hdr_fg: str
    table_zebra: str
    table_total_bg: str
    positive: str
    negative: str
    warning: str
    chart_palette: tuple[str, ...]
    is_dark: bool = False
    heading_font: str = "Calibri"
    body_font: str = "Calibri"
    mono_font: str = "Consolas"
    brand_name: str = ""
    footer_text: str = ""
    use_scheme_clr: bool = False
    logo_position: str = "top_right"
    logo_width_in: float = 1.35
    slide_w: int = SLIDE_W
    slide_h: int = SLIDE_H

    def to_metadata_dict(self) -> dict[str, Any]:
        """Serialize resolved theme tokens for exact persistence in `docProps/custom.xml` (N4)."""
        return {
            "name": self.name[:64],
            "cover_bg": self.cover_bg,
            "cover_panel": self.cover_panel,
            "cover_sub": self.cover_sub,
            "cover_meta": self.cover_meta,
            "bg": self.bg,
            "surface": self.surface,
            "border": self.border,
            "accent": self.accent,
            "accent_soft": self.accent_soft,
            "title": self.title,
            "text": self.text,
            "muted": self.muted,
            "footer": self.footer,
            "table_hdr_bg": self.table_hdr_bg,
            "table_hdr_fg": self.table_hdr_fg,
            "table_zebra": self.table_zebra,
            "table_total_bg": self.table_total_bg,
            "positive": self.positive,
            "negative": self.negative,
            "warning": self.warning,
            "chart_palette": list(self.chart_palette),
            "is_dark": bool(self.is_dark),
            "heading_font": self.heading_font,
            "body_font": self.body_font,
            "mono_font": self.mono_font,
            "brand_name": self.brand_name,
            "footer_text": self.footer_text,
            "use_scheme_clr": bool(self.use_scheme_clr),
        }

    @classmethod
    def from_metadata_dict(
        cls,
        raw: dict[str, Any],
        *,
        slide_w: int = SLIDE_W,
        slide_h: int = SLIDE_H,
    ) -> DeckTheme | None:
        """Reconstruct a validated `DeckTheme` from a stored `ConclaveDeckTheme` custom property (N4)."""
        if not isinstance(raw, dict):
            return None
        color_fields = (
            "cover_bg",
            "cover_panel",
            "cover_sub",
            "cover_meta",
            "bg",
            "surface",
            "border",
            "accent",
            "accent_soft",
            "title",
            "text",
            "muted",
            "footer",
            "table_hdr_bg",
            "table_hdr_fg",
            "table_zebra",
            "table_total_bg",
            "positive",
            "negative",
            "warning",
        )
        parsed_colors: dict[str, str] = {}
        for f in color_fields:
            hx = normalize_hex(raw.get(f))
            if not hx:
                return None
            parsed_colors[f] = hx
        raw_pal = raw.get("chart_palette")
        if not isinstance(raw_pal, list) or not raw_pal:
            return None
        pal: list[str] = []
        for c in raw_pal[:8]:
            hx = normalize_hex(c)
            if hx:
                pal.append(hx)
        if not pal:
            return None
        return cls(
            name=str(raw.get("name") or "custom").strip()[:64] or "custom",
            chart_palette=tuple(pal),
            is_dark=bool(raw.get("is_dark", is_dark_color(parsed_colors["bg"]))),
            heading_font=_clean_font_name(raw.get("heading_font")),
            body_font=_clean_font_name(raw.get("body_font")),
            mono_font=_clean_font_name(raw.get("mono_font"), "Consolas"),
            brand_name=str(raw.get("brand_name") or "").strip()[:80],
            footer_text=str(raw.get("footer_text") or "").strip()[:140],
            use_scheme_clr=bool(raw.get("use_scheme_clr", False)),
            slide_w=slide_w,
            slide_h=slide_h,
            **parsed_colors,
        )


THEMES: dict[str, DeckTheme] = {
    "institutional": DeckTheme(
        name="institutional",
        cover_bg="0F172A",
        cover_panel="1E293B",
        cover_sub="CBD5E1",
        cover_meta="94A3B8",
        bg="FFFFFF",
        surface="F8FAFC",
        border="E2E8F0",
        accent="2563EB",
        accent_soft="EFF6FF",
        title="0F172A",
        text="1E293B",
        muted="64748B",
        footer="94A3B8",
        table_hdr_bg="0F172A",
        table_hdr_fg="FFFFFF",
        table_zebra="F8FAFC",
        table_total_bg="EFF6FF",
        positive="059669",
        negative="DC2626",
        warning="D97706",
        chart_palette=("2563EB", "0F172A", "059669", "D97706", "7C3AED", "0891B2"),
        is_dark=False,
    ),
    "midnight": DeckTheme(
        name="midnight",
        cover_bg="090E1A",
        cover_panel="111A2E",
        cover_sub="CBD5E1",
        cover_meta="94A3B8",
        bg="0B1120",
        surface="131C31",
        border="24324D",
        accent="38BDF8",
        accent_soft="162642",
        title="F8FAFC",
        text="E2E8F0",
        muted="94A3B8",
        footer="64748B",
        table_hdr_bg="1E293B",
        table_hdr_fg="F8FAFC",
        table_zebra="10182B",
        table_total_bg="172947",
        positive="34D399",
        negative="F87171",
        warning="FBBF24",
        chart_palette=("38BDF8", "818CF8", "34D399", "FBBF24", "F472B6", "2DD4BF"),
        is_dark=True,
    ),
    "forest": DeckTheme(
        name="forest",
        cover_bg="062C26",
        cover_panel="0B3F36",
        cover_sub="CCFBF1",
        cover_meta="99F6E4",
        bg="FFFFFF",
        surface="F8FAF9",
        border="DCE7E3",
        accent="047857",
        accent_soft="ECFDF5",
        title="062C26",
        text="1E293B",
        muted="5F716C",
        footer="94A3B8",
        table_hdr_bg="062C26",
        table_hdr_fg="FFFFFF",
        table_zebra="F4F9F7",
        table_total_bg="ECFDF5",
        positive="059669",
        negative="DC2626",
        warning="D97706",
        chart_palette=("047857", "0F172A", "0891B2", "D97706", "2563EB", "65A30D"),
        is_dark=False,
    ),
    "executive_slate": DeckTheme(
        name="executive_slate",
        cover_bg="1E293B",
        cover_panel="334155",
        cover_sub="E2E8F0",
        cover_meta="94A3B8",
        bg="FFFFFF",
        surface="F8FAFC",
        border="CBD5E1",
        accent="0369A1",
        accent_soft="F0F9FF",
        title="0F172A",
        text="334155",
        muted="64748B",
        footer="94A3B8",
        table_hdr_bg="1E293B",
        table_hdr_fg="FFFFFF",
        table_zebra="F8FAFC",
        table_total_bg="F0F9FF",
        positive="059669",
        negative="DC2626",
        warning="D97706",
        chart_palette=("0369A1", "334155", "0D9488", "D97706", "4F46E5", "64748B"),
        is_dark=False,
    ),
    "burgundy": DeckTheme(
        name="burgundy",
        cover_bg="450A1B",
        cover_panel="641229",
        cover_sub="FCE7F3",
        cover_meta="FBCFE8",
        bg="FFFFFF",
        surface="FDFBFC",
        border="E5D5DA",
        accent="9F1239",
        accent_soft="FFF1F2",
        title="3B0A18",
        text="1F2937",
        muted="6B7280",
        footer="9CA3AF",
        table_hdr_bg="450A1B",
        table_hdr_fg="FFFFFF",
        table_zebra="FBF7F8",
        table_total_bg="FFF1F2",
        positive="047857",
        negative="B91C1C",
        warning="B45309",
        chart_palette=("9F1239", "1F2937", "0F766E", "B45309", "4338CA", "64748B"),
        is_dark=False,
    ),
    "warm_sand": DeckTheme(
        name="warm_sand",
        cover_bg="1C1917",
        cover_panel="292524",
        cover_sub="E7E5E4",
        cover_meta="A8A29E",
        bg="FAF8F5",
        surface="F3EFEA",
        border="DDD6CC",
        accent="B45309",
        accent_soft="FEF3C7",
        title="1C1917",
        text="292524",
        muted="78716C",
        footer="A8A29E",
        table_hdr_bg="1C1917",
        table_hdr_fg="FAF8F5",
        table_zebra="F3EFEA",
        table_total_bg="FEF3C7",
        positive="15803D",
        negative="B91C1C",
        warning="B45309",
        chart_palette=("B45309", "1C1917", "0F766E", "1D4ED8", "7C2D12", "57534E"),
        is_dark=False,
    ),
    "cobalt_dark": DeckTheme(
        name="cobalt_dark",
        cover_bg="071426",
        cover_panel="0F2442",
        cover_sub="DBEAFE",
        cover_meta="93C5FD",
        bg="0A192F",
        surface="112240",
        border="233554",
        accent="60A5FA",
        accent_soft="172A45",
        title="F8FAFC",
        text="CCD6F6",
        muted="8892B0",
        footer="64748B",
        table_hdr_bg="172A45",
        table_hdr_fg="F8FAFC",
        table_zebra="0E1F38",
        table_total_bg="1D3557",
        positive="34D399",
        negative="F87171",
        warning="FBBF24",
        chart_palette=("60A5FA", "34D399", "A78BFA", "FBBF24", "F472B6", "38BDF8"),
        is_dark=True,
    ),
}

_PRESET_ALIASES = {
    "dark": "midnight",
    "obsidian": "midnight",
    "midnight": "midnight",
    "forest": "forest",
    "green": "forest",
    "emerald": "forest",
    "wealth": "forest",
    "slate": "executive_slate",
    "executive_slate": "executive_slate",
    "charcoal": "executive_slate",
    "burgundy": "burgundy",
    "crimson": "burgundy",
    "maroon": "burgundy",
    "red": "burgundy",
    "warm_sand": "warm_sand",
    "sand": "warm_sand",
    "ivory": "warm_sand",
    "consulting": "warm_sand",
    "cobalt_dark": "cobalt_dark",
    "cobalt": "cobalt_dark",
    "navy_dark": "cobalt_dark",
    "institutional": "institutional",
    "navy": "institutional",
    "default": "institutional",
}


def _clean_font_name(val: Any, fallback: str = "Calibri") -> str:
    s = _XML_CTRL_RE.sub("", str(val or "")).strip()
    if not s or s.startswith("+") or len(s) > 64:
        return fallback
    return s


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

    # Derive cohesive surface, border, text, title, muted, cover, and table colors
    if eff_dark:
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
    else:
        surface = normalize_hex(ov.get("surface")) or blend_hex(eff_bg, eff_primary, 0.035)
        border = normalize_hex(ov.get("border")) or blend_hex(eff_bg, eff_primary, 0.14)
        title = normalize_hex(ov.get("title")) or ensure_contrast(eff_primary, eff_bg, 5.5)
        text = normalize_hex(ov.get("text")) or "1E293B"
        muted = normalize_hex(ov.get("muted")) or "64748B"
        footer = normalize_hex(ov.get("footer")) or "94A3B8"
        accent_soft = normalize_hex(ov.get("accent_soft")) or blend_hex("FFFFFF", eff_accent, 0.09)
        cover_bg = normalize_hex(ov.get("cover_bg")) or (
            eff_primary if is_dark_color(eff_primary) else blend_hex(eff_primary, "0F172A", 0.65)
        )
        cover_panel = normalize_hex(ov.get("cover_panel")) or blend_hex(cover_bg, "FFFFFF", 0.10)
        table_hdr_bg = normalize_hex(ov.get("table_hdr_bg")) or eff_primary
        table_zebra = normalize_hex(ov.get("table_zebra")) or blend_hex(eff_bg, eff_primary, 0.03)
        table_total_bg = normalize_hex(ov.get("table_total_bg")) or blend_hex(eff_bg, eff_accent, 0.10)
        positive = normalize_hex(ov.get("positive")) or "059669"
        negative = normalize_hex(ov.get("negative")) or "DC2626"
        warning = normalize_hex(ov.get("warning")) or "D97706"

    # WCAG contrast hardening across every foreground/background surface
    title = ensure_contrast(title, eff_bg, 4.5)
    text = ensure_contrast(text, eff_bg, 4.5)
    text = ensure_contrast(text, surface, 4.5)
    muted = ensure_contrast(muted, eff_bg, 3.0)
    eff_accent = ensure_contrast(eff_accent, eff_bg, 2.8)
    table_hdr_fg = normalize_hex(ov.get("table_hdr_fg")) or (
        "FFFFFF" if contrast_ratio("FFFFFF", table_hdr_bg) >= contrast_ratio("0F172A", table_hdr_bg) else "0F172A"
    )
    table_hdr_fg = ensure_contrast(table_hdr_fg, table_hdr_bg, 4.5)
    cover_sub = normalize_hex(ov.get("cover_sub")) or ensure_contrast(blend_hex("FFFFFF", cover_bg, 0.20), cover_bg, 4.5)
    cover_meta = normalize_hex(ov.get("cover_meta")) or ensure_contrast(blend_hex("FFFFFF", cover_bg, 0.35), cover_bg, 3.5)

    # Chart palette: prioritize explicit list, else lead with accent + primary + distinct complementary tones
    raw_pal = ov.get("chart_palette") or chart_palette
    pal: list[str] = []
    if isinstance(raw_pal, (list, tuple)):
        for c in raw_pal:
            hx = normalize_hex(c)
            if hx and hx not in pal and contrast_ratio(hx, eff_bg) >= 1.6:
                pal.append(hx)
    if not pal:
        for cand in (eff_accent, eff_primary, positive, warning, "7C3AED", "0891B2"):
            if cand not in pal and contrast_ratio(cand, eff_bg) >= 1.6:
                pal.append(cand)
    for fb in ("2563EB", "0F172A", "059669", "D97706", "7C3AED", "0891B2"):
        if len(pal) >= 6:
            break
        c_fb = ensure_contrast(fb, eff_bg, 2.2)
        if c_fb not in pal:
            pal.append(c_fb)

    return DeckTheme(
        name=name,
        cover_bg=cover_bg,
        cover_panel=cover_panel,
        cover_sub=cover_sub,
        cover_meta=cover_meta,
        bg=eff_bg,
        surface=surface,
        border=border,
        accent=eff_accent,
        accent_soft=accent_soft,
        title=title,
        text=text,
        muted=muted,
        footer=footer,
        table_hdr_bg=table_hdr_bg,
        table_hdr_fg=table_hdr_fg,
        table_zebra=table_zebra,
        table_total_bg=table_total_bg,
        positive=positive,
        negative=negative,
        warning=warning,
        chart_palette=tuple(pal[:6]),
        is_dark=eff_dark,
        heading_font=_clean_font_name(heading_font),
        body_font=_clean_font_name(body_font),
        mono_font=_clean_font_name(mono_font, "Consolas"),
        brand_name=str(ov.get("brand_name") or ov.get("name") or "").strip()[:80],
        footer_text=str(ov.get("footer_text") or ov.get("confidentiality") or ov.get("disclaimer") or "").strip()[:140],
        use_scheme_clr=bool(use_scheme_clr),
        logo_position=str(ov.get("logo_position") or "top_right").strip().lower(),
        logo_width_in=_safe_logo_width(ov.get("logo_width_in"), 1.35),
        slide_w=slide_w,
        slide_h=slide_h,
    )


def theme_from_template_catalog(cat: TemplateCatalog) -> DeckTheme:
    """Derive a WCAG-safe `DeckTheme` directly from an inspected corporate PowerPoint template."""
    # H3: Exact round-trip for Conclave's own built-in presets when theme XML matches the preset unchanged
    preset_key = (cat.theme_name or "").strip().lower()
    if preset_key in THEMES:
        p = THEMES[preset_key]
        cat_bg = cat.master_bg_hex or cat.resolve_scheme_hex("bg1")
        cat_acc = cat.clr_scheme.get("accent1")
        if (
            (cat_acc is None or cat_acc == p.accent)
            and (cat_bg is None or cat_bg == p.bg)
            and cat.major_font == p.heading_font
            and cat.minor_font == p.body_font
        ):
            return replace(p, slide_w=cat.slide_w, slide_h=cat.slide_h)

    if cat.styling_mode == "slide_shapes" and cat.detected_slide_palette:
        bg = cat.detected_slide_bg or cat.master_bg_hex or cat.resolve_scheme_hex("bg1") or "FFFFFF"
        pal = [c for c in cat.detected_slide_palette if contrast_ratio(c, bg) >= 1.8]
        primary = pal[0] if pal else "0F172A"
        accent = pal[1] if len(pal) > 1 else primary
        h_font = cat.detected_fonts[0] if cat.detected_fonts else cat.major_font
        b_font = cat.detected_fonts[1] if len(cat.detected_fonts) > 1 else h_font
        return _synthesize_theme_from_colors(
            name=cat.theme_name or "TemplateBrand",
            primary=primary,
            accent=accent,
            bg=bg,
            heading_font=h_font,
            body_font=b_font,
            chart_palette=tuple(pal[:6]) if pal else None,
            use_scheme_clr=False,
            slide_w=cat.slide_w,
            slide_h=cat.slide_h,
        )

    bg = cat.master_bg_hex or cat.resolve_scheme_hex("bg1") or "FFFFFF"
    dark_bg = is_dark_color(bg)
    tx1 = cat.resolve_scheme_hex("tx1") or ("F8FAFC" if dark_bg else "0F172A")
    tx2 = cat.resolve_scheme_hex("tx2") or cat.clr_scheme.get("dk2") or tx1
    bg2 = cat.resolve_scheme_hex("bg2")
    accents = [
        cat.clr_scheme[k]
        for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
        if k in cat.clr_scheme
    ]
    accent = accents[0] if accents else "2563EB"
    # N4: On dark decks `tx2` is a light text slot; derive dark `primary` from dark `bg2`/`bg` so cover/table headers stay dark!
    if dark_bg:
        primary = bg2 if (bg2 and is_dark_color(bg2)) else bg
    else:
        primary = tx2 if (tx2 and contrast_ratio(tx2, bg) >= 2.5) else tx1
    # Check if the cover layout has an explicit dark brand background
    cover_layout = cat.pick_layout(prefer_roles=("cover",))
    cover_bg = cover_layout.bg_hex if (cover_layout and cover_layout.bg_hex) else None
    ov: dict[str, Any] = {"title": tx1, "text": tx2 if (dark_bg and tx2 and contrast_ratio(tx2, bg) >= 4.5) else tx1}
    if bg2 and bg2 != bg and is_dark_color(bg2) == dark_bg:
        ov["surface"] = bg2
    if cover_bg:
        ov["cover_bg"] = cover_bg
    has_tpl_placeholders = any(l.placeholders for l in cat.layouts)
    return _synthesize_theme_from_colors(
        name=cat.theme_name or "CorporateTemplate",
        primary=primary,
        accent=accent,
        bg=bg,
        heading_font=cat.major_font,
        body_font=cat.minor_font,
        chart_palette=tuple(accents[:6]) if accents else None,
        overrides=ov,
        use_scheme_clr=has_tpl_placeholders,
        slide_w=cat.slide_w,
        slide_h=cat.slide_h,
    )


def resolve_theme(
    name: str | dict[str, Any] | None,
    *,
    brand: dict[str, Any] | None = None,
    template_catalog: TemplateCatalog | None = None,
    saved_theme: DeckTheme | None = None,
) -> DeckTheme:
    """Resolve a built-in preset name, custom Brand Kit dict, and/or corporate template into a `DeckTheme`."""
    explicit_dict: dict[str, Any] = {}
    preset_name: str | None = None
    if isinstance(name, dict):
        explicit_dict.update(name)
        if isinstance(name.get("base"), str):
            preset_name = name["base"]
        elif isinstance(name.get("preset"), str):
            preset_name = name["preset"]
    elif isinstance(name, str) and name.strip():
        preset_name = name.strip()

    if isinstance(brand, dict):
        # Flatten nested `colors` dict if provided
        if isinstance(brand.get("colors"), dict):
            explicit_dict.update(brand["colors"])
        for k, v in brand.items():
            if k != "colors" and v is not None:
                explicit_dict[k] = v
        if isinstance(brand.get("base"), str) and not preset_name:
            preset_name = brand["base"]
        if isinstance(brand.get("preset"), str) and not preset_name:
            preset_name = brand["preset"]

    if isinstance(explicit_dict.get("colors"), dict):
        nested = explicit_dict.pop("colors")
        explicit_dict = {**nested, **explicit_dict}

    # Base theme: persisted ConclaveDeckTheme (for exact dark/brand mutate round-trip, N4) or corporate template
    if saved_theme is not None and (not preset_name or preset_name.lower() in ("auto", "template")):
        base = saved_theme
        if template_catalog is not None:
            base = replace(base, slide_w=template_catalog.slide_w, slide_h=template_catalog.slide_h)
    elif template_catalog is not None and (not preset_name or preset_name.lower() in ("auto", "template", "institutional")):
        base = theme_from_template_catalog(template_catalog)
    else:
        key = _PRESET_ALIASES.get((preset_name or "institutional").strip().lower(), "institutional")
        base = THEMES[key]
        if template_catalog is not None:
            base = replace(base, slide_w=template_catalog.slide_w, slide_h=template_catalog.slide_h)

    if not explicit_dict:
        return base

    # Check whether custom colors were provided
    color_keys = {
        "primary",
        "secondary",
        "accent",
        "bg",
        "background",
        "surface",
        "border",
        "title",
        "text",
        "muted",
        "footer",
        "cover_bg",
        "cover_panel",
        "cover_sub",
        "cover_meta",
        "table_hdr_bg",
        "table_hdr_fg",
        "table_zebra",
        "table_total_bg",
        "positive",
        "negative",
        "warning",
        "chart_palette",
        "is_dark",
        "dark",
    }
    has_color_ov = any(k in explicit_dict for k in color_keys)

    h_font = _clean_font_name(
        explicit_dict.get("heading_font") or explicit_dict.get("major_font") or explicit_dict.get("font"),
        base.heading_font,
    )
    b_font = _clean_font_name(
        explicit_dict.get("body_font") or explicit_dict.get("minor_font") or explicit_dict.get("font"),
        base.body_font,
    )
    m_font = _clean_font_name(explicit_dict.get("mono_font"), base.mono_font)

    use_scheme = (
        bool(explicit_dict["use_theme_colors"])
        if "use_theme_colors" in explicit_dict
        else (base.use_scheme_clr and not has_color_ov)
    )

    if not has_color_ov:
        return replace(
            base,
            heading_font=h_font,
            body_font=b_font,
            mono_font=m_font,
            brand_name=str(explicit_dict.get("brand_name") or explicit_dict.get("name") or base.brand_name).strip()[:80],
            footer_text=str(
                explicit_dict.get("footer_text")
                or explicit_dict.get("confidentiality")
                or explicit_dict.get("disclaimer")
                or base.footer_text
            ).strip()[:140],
            use_scheme_clr=use_scheme,
            logo_position=str(explicit_dict.get("logo_position") or base.logo_position).strip().lower(),
            logo_width_in=_safe_logo_width(explicit_dict.get("logo_width_in"), base.logo_width_in),
        )

    primary = (
        normalize_hex(explicit_dict.get("primary"))
        or normalize_hex(explicit_dict.get("table_hdr_bg"))
        or base.table_hdr_bg
    )
    accent = (
        normalize_hex(explicit_dict.get("accent"))
        or normalize_hex(explicit_dict.get("secondary"))
        or base.accent
    )
    bg = normalize_hex(explicit_dict.get("bg") or explicit_dict.get("background")) or (
        None if ("is_dark" in explicit_dict or "dark" in explicit_dict) else base.bg
    )
    is_dark_flag: bool | None = None
    if "is_dark" in explicit_dict:
        is_dark_flag = bool(explicit_dict["is_dark"])
    elif "dark" in explicit_dict:
        is_dark_flag = bool(explicit_dict["dark"])
    elif bg is None:
        is_dark_flag = base.is_dark

    return _synthesize_theme_from_colors(
        name=str(explicit_dict.get("name") or explicit_dict.get("brand_name") or "custom").strip()[:48] or "custom",
        primary=primary,
        accent=accent,
        bg=bg,
        is_dark=is_dark_flag,
        heading_font=h_font,
        body_font=b_font,
        mono_font=m_font,
        chart_palette=None,
        overrides=explicit_dict,
        use_scheme_clr=use_scheme,
        slide_w=base.slide_w,
        slide_h=base.slide_h,
    )


def _clean(val: Any) -> str:
    return _XML_CTRL_RE.sub("", str(val if val is not None else ""))


def _esc_attr(val: Any) -> str:
    return html_mod.escape(_clean(val), quote=True)


def _esc_text(val: Any) -> str:
    return html_mod.escape(_clean(val), quote=False)


def _color_xml(hex_val: str, *, scheme_slot: str | None = None, theme: DeckTheme | None = None) -> str:
    if theme is not None and theme.use_scheme_clr and scheme_slot:
        return f'<a:schemeClr val="{scheme_slot}"/>'
    h = normalize_hex(hex_val) or "0F172A"
    return f'<a:srgbClr val="{h}"/>'


def _tone_color(theme: DeckTheme, tone: str | None) -> str:
    t = (tone or "").strip().lower()
    if t in ("positive", "good", "green", "up", "bullish", "ok", "success"):
        return theme.positive
    if t in ("negative", "bad", "red", "down", "bearish", "risk", "danger", "alert"):
        return theme.negative
    if t in ("warning", "warn", "amber", "caution", "neutral_warn"):
        return theme.warning
    return theme.accent


def _tone_scheme(theme: DeckTheme, tone: str | None) -> str | None:
    t = (tone or "").strip().lower()
    if t in ("positive", "good", "green", "up", "bullish", "ok", "success", "negative", "bad", "red", "down", "bearish", "risk", "danger", "alert", "warning", "warn", "amber", "caution", "neutral_warn"):
        return None
    return "accent1" if theme.use_scheme_clr else None


def _infer_delta_tone(delta: str | None, explicit_tone: str | None) -> str | None:
    if explicit_tone:
        return explicit_tone
    s = (delta or "").strip()
    if not s:
        return None
    if s.startswith(("+", "▲", "↑")):
        return "positive"
    if s.startswith(("-", "−", "▼", "↓")):
        return "negative"
    return None


def _runs_xml(
    text: str,
    *,
    sz: int,
    color: str,
    bold: bool = False,
    bold_color: str | None = None,
    font: str = "Calibri",
    parse_bold: bool = True,
    scheme_slot: str | None = None,
    bold_scheme_slot: str | None = None,
    theme: DeckTheme | None = None,
) -> str:
    """Build DrawingML `<a:r>` elements, converting `**lead-in**` spans into bold runs."""
    raw = _clean(text)
    f_esc = _esc_attr(font or "Calibri")
    if not raw:
        return (
            f'<a:endParaRPr lang="en-US" sz="{sz}">'
            f'<a:solidFill>{_color_xml(color, scheme_slot=scheme_slot, theme=theme)}</a:solidFill>'
            f'<a:latin typeface="{f_esc}"/></a:endParaRPr>'
        )

    def _run(chunk: str, is_b: bool, clr: str, slot: str | None) -> str:
        b_attr = ' b="1"' if is_b else ""
        return (
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{sz}"{b_attr} dirty="0">'
            f'<a:solidFill>{_color_xml(clr, scheme_slot=slot, theme=theme)}</a:solidFill>'
            f'<a:latin typeface="{f_esc}"/><a:cs typeface="{f_esc}"/>'
            "</a:rPr>"
            f"<a:t>{_esc_text(chunk)}</a:t>"
            "</a:r>"
        )

    if not parse_bold or "**" not in raw:
        if parse_bold and not bold and bold_color and ": " in raw:
            head, rest = raw.split(": ", 1)
            if 2 <= len(head) <= 44 and not head.startswith(("http", "www")):
                return _run(head + ": ", True, bold_color, bold_scheme_slot) + _run(rest, False, color, scheme_slot)
        return _run(raw, bold, color, scheme_slot)

    parts: list[str] = []
    pos = 0
    for m in _BOLD_SPAN_RE.finditer(raw):
        if m.start() > pos:
            parts.append(_run(raw[pos : m.start()], bold, color, scheme_slot))
        parts.append(_run(m.group(1), True, bold_color or color, bold_scheme_slot or scheme_slot))
        pos = m.end()
    if pos < len(raw):
        parts.append(_run(raw[pos:], bold, color, scheme_slot))
    return "".join(parts)


class _ShapeSeq:
    def __init__(self, start: int = 2) -> None:
        self._n = start

    def next(self) -> int:
        v = self._n
        self._n += 1
        return v


def _rect_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    fill: str | None = None,
    fill_scheme: str | None = None,
    border: str | None = None,
    border_w: int = 9525,
    rounded: bool = False,
    radius_adj: int = 4500,
    theme: DeckTheme | None = None,
) -> str:
    geom = (
        f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {radius_adj}"/></a:avLst></a:prstGeom>'
        if rounded
        else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    )
    fill_xml = (
        f'<a:solidFill>{_color_xml(fill, scheme_slot=fill_scheme, theme=theme)}</a:solidFill>'
        if fill
        else "<a:noFill/>"
    )
    ln_xml = (
        f'<a:ln w="{border_w}"><a:solidFill>{_color_xml(border)}</a:solidFill></a:ln>'
        if border
        else '<a:ln><a:noFill/></a:ln>'
    )
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f"{geom}{fill_xml}{ln_xml}"
        "</p:spPr>"
        '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
        "</p:sp>"
    )


def _ellipse_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    fill: str | None = None,
    fill_scheme: str | None = None,
    border: str | None = None,
    border_w: int = 12_700,
    paragraphs_xml: list[str] | None = None,
    theme: DeckTheme | None = None,
) -> str:
    fill_xml = (
        f'<a:solidFill>{_color_xml(fill, scheme_slot=fill_scheme, theme=theme)}</a:solidFill>'
        if fill
        else "<a:noFill/>"
    )
    ln_xml = (
        f'<a:ln w="{border_w}"><a:solidFill>{_color_xml(border)}</a:solidFill></a:ln>'
        if border
        else '<a:ln><a:noFill/></a:ln>'
    )
    tx = "".join(paragraphs_xml) if paragraphs_xml else "<a:p/>"
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        f"{fill_xml}{ln_xml}"
        "</p:spPr>"
        f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>{tx}</p:txBody>'
        "</p:sp>"
    )


def _text_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    paragraphs_xml: list[str],
    *,
    fill: str | None = None,
    border: str | None = None,
    rounded: bool = False,
    radius_adj: int = 4500,
    l_ins: int = 0,
    t_ins: int = 0,
    r_ins: int = 0,
    b_ins: int = 0,
    anchor: str = "t",
) -> str:
    geom = (
        f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {radius_adj}"/></a:avLst></a:prstGeom>'
        if rounded
        else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    )
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    ln_xml = (
        f'<a:ln w="9525"><a:solidFill><a:srgbClr val="{border}"/></a:solidFill></a:ln>'
        if border
        else '<a:ln><a:noFill/></a:ln>'
    )
    body_pr = (
        f'<a:bodyPr wrap="square" lIns="{l_ins}" tIns="{t_ins}" '
        f'rIns="{r_ins}" bIns="{b_ins}" anchor="{anchor}"/>'
    )
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f"{geom}{fill_xml}{ln_xml}"
        "</p:spPr>"
        f'<p:txBody>{body_pr}<a:lstStyle/>{"".join(paragraphs_xml) or "<a:p/>"}</p:txBody>'
        "</p:sp>"
    )


def _placeholder_shape(
    seq: _ShapeSeq,
    ph: PlaceholderSpec,
    paragraphs_xml: list[str],
) -> str:
    """Emit a native PowerPoint placeholder `<p:sp>` inheriting layout/master geometry and styles."""
    ph_attrs = []
    if ph.ph_type and ph.ph_type != "obj":
        ph_attrs.append(f'type="{_esc_attr(ph.ph_type)}"')
    if ph.idx is not None:
        ph_attrs.append(f'idx="{_esc_attr(ph.idx)}"')
    ph_xml = f"<p:ph {' '.join(ph_attrs)}/>" if ph_attrs else "<p:ph/>"
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(ph.name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{ph_xml}</p:nvPr></p:nvSpPr>'
        "<p:spPr/>"
        f'<p:txBody><a:bodyPr/><a:lstStyle/>{"".join(paragraphs_xml) or "<a:p/>"}</p:txBody>'
        "</p:sp>"
    )


def _inherited_para(text: str, *, bold_lead: bool = False, level: int = 0) -> str:
    """Emit a clean `<a:p>` that inherits font family, size, color, and bullets from the Slide Layout."""
    raw = _clean(text)
    ppr = f'<a:pPr lvl="{level}"/>' if level > 0 else ""
    if not raw:
        return f"<a:p>{ppr}</a:p>"
    if bold_lead and "**" in raw:
        parts: list[str] = []
        pos = 0
        for m in _BOLD_SPAN_RE.finditer(raw):
            if m.start() > pos:
                parts.append(f'<a:r><a:rPr lang="en-US" dirty="0"/><a:t>{_esc_text(raw[pos:m.start()])}</a:t></a:r>')
            parts.append(f'<a:r><a:rPr lang="en-US" b="1" dirty="0"/><a:t>{_esc_text(m.group(1))}</a:t></a:r>')
            pos = m.end()
        if pos < len(raw):
            parts.append(f'<a:r><a:rPr lang="en-US" dirty="0"/><a:t>{_esc_text(raw[pos:])}</a:t></a:r>')
        return f"<a:p>{ppr}{''.join(parts)}</a:p>"
    if bold_lead and ": " in raw:
        head, rest = raw.split(": ", 1)
        if 2 <= len(head) <= 44 and not head.startswith(("http", "www")):
            return (
                f"<a:p>{ppr}"
                f'<a:r><a:rPr lang="en-US" b="1" dirty="0"/><a:t>{_esc_text(head + ": ")}</a:t></a:r>'
                f'<a:r><a:rPr lang="en-US" dirty="0"/><a:t>{_esc_text(rest)}</a:t></a:r>'
                "</a:p>"
            )
    return f'<a:p>{ppr}<a:r><a:rPr lang="en-US" dirty="0"/><a:t>{_esc_text(raw)}</a:t></a:r></a:p>'


def _para(
    text: str,
    *,
    sz: int,
    color: str,
    bold: bool = False,
    bold_color: str | None = None,
    align: str = "l",
    spc_aft: int = 0,
    spc_bef: int = 0,
    ln_spc_pct: int = 118_000,
    bullet_color: str | None = None,
    bullet_scheme: str | None = None,
    parse_bold: bool = True,
    font: str = "Calibri",
    scheme_slot: str | None = None,
    bold_scheme_slot: str | None = None,
    theme: DeckTheme | None = None,
) -> str:
    ppr_attrs = f' algn="{align}"'
    if bullet_color:
        ppr_attrs += ' marL="210000" indent="-210000"'
    inner_ppr: list[str] = [f'<a:lnSpc><a:spcPct val="{ln_spc_pct}"/></a:lnSpc>']
    if spc_bef > 0:
        inner_ppr.append(f'<a:spcBef><a:spcPts val="{spc_bef}"/></a:spcBef>')
    if spc_aft > 0:
        inner_ppr.append(f'<a:spcAft><a:spcPts val="{spc_aft}"/></a:spcAft>')
    prefix = ""
    f_esc = _esc_attr(font or "Calibri")
    if bullet_color:
        prefix = (
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{max(900, sz - 150)}" b="1" dirty="0">'
            f'<a:solidFill>{_color_xml(bullet_color, scheme_slot=bullet_scheme, theme=theme)}</a:solidFill>'
            f'<a:latin typeface="{f_esc}"/></a:rPr>'
            "<a:t>▪  </a:t>"
            "</a:r>"
        )
    runs = _runs_xml(
        text,
        sz=sz,
        color=color,
        bold=bold,
        bold_color=bold_color,
        font=font,
        parse_bold=parse_bold,
        scheme_slot=scheme_slot,
        bold_scheme_slot=bold_scheme_slot,
        theme=theme,
    )
    return f"<a:p><a:pPr{ppr_attrs}>{''.join(inner_ppr)}</a:pPr>{prefix}{runs}</a:p>"


def _slide_shell(shapes: list[str], *, bg_hex: str | None = None) -> str:
    bg_xml = (
        f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        if bg_hex
        else ""
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld>"
        f"{bg_xml}"
        "<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        + "".join(shapes)
        + "</p:spTree></p:cSld>"
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        "</p:sld>"
    )


def _pic_shape(
    seq: _ShapeSeq,
    name: str,
    rid: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    src_rect: tuple[int, int, int, int] | None = None,
) -> str:
    crop_xml = (
        f'<a:srcRect l="{src_rect[0]}" t="{src_rect[1]}" r="{src_rect[2]}" b="{src_rect[3]}"/>'
        if src_rect
        else ""
    )
    return (
        "<p:pic>"
        f'<p:nvPicPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/>{crop_xml}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</p:spPr>"
        "</p:pic>"
    )


def _boxes_overlap(
    a: tuple[int, int, int, int],
    b: tuple[int, int, int, int],
    pad: int = 30_000,
) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    if aw <= 0 or ah <= 0 or bw <= 0 or bh <= 0:
        return False
    return not (
        ax + aw + pad <= bx
        or bx + bw + pad <= ax
        or ay + ah + pad <= by
        or by + bh + pad <= ay
    )


def _place_logo(
    seq: _ShapeSeq,
    logo: BrandLogoAsset | None,
    extra_rels: list[tuple[str, str]],
    *,
    slide_w: int,
    slide_h: int,
    position: str,
    width_in: float,
    is_cover: bool = False,
    avoid_boxes: tuple[tuple[int, int, int, int], ...] = (),
    warnings: list[str] | None = None,
    slide_label: str = "",
) -> tuple[str | None, int]:
    """Place a corporate logo cleanly inside safe margins; avoids overlapping master logos or placeholders
    and reports relocation/omission via `warnings` (M8, N5)."""
    if logo is None:
        return None, 0
    max_w = int(width_in * 914_400)
    max_h = int((0.72 if is_cover else 0.50) * 914_400)
    margin_x = max(457_200, int(slide_w * 0.052))
    pos = (position or "top_right").strip().lower()

    def _slot_rect(p_key: str) -> tuple[int, int, int, int, str, str]:
        if is_cover and p_key == "cover_default":
            return margin_x + 120_000, 420_000, max_w, max_h, "l", "t"
        if p_key == "bottom_right":
            return slide_w - margin_x - max_w, slide_h - max_h - 140_000, max_w, max_h, "r", "b"
        if p_key == "bottom_left":
            return margin_x, slide_h - max_h - 140_000, max_w, max_h, "l", "b"
        if p_key == "top_left":
            return margin_x, 180_000, max_w, max_h, "l", "t"
        return slide_w - margin_x - max_w, 220_000, max_w, max_h, "r", "ctr"

    if is_cover:
        candidates = ["cover_default", "top_right", "bottom_right", "bottom_left"]
    else:
        candidates = [pos]
        for fb in ("bottom_right", "bottom_left", "top_right", "top_left"):
            if fb not in candidates:
                candidates.append(fb)

    chosen: tuple[str, int, int, int, int] | None = None
    for cand in candidates:
        bx, by, bw, bh, ax, ay = _slot_rect(cand)
        lx, ly, lw, lh, _ = fit_image_box(
            logo.width_px, logo.height_px, bx, by, bw, bh, fit="contain", align_x=ax, align_y=ay
        )
        if not avoid_boxes or not any(_boxes_overlap((lx, ly, lw, lh), ab) for ab in avoid_boxes):
            chosen = (cand, lx, ly, lw, lh)
            break
    ctx = f" on {slide_label}" if slide_label else ""
    if chosen is None:
        if warnings is not None:
            warnings.append(f"brand logo omitted{ctx}: all corner positions overlapped template placeholders or master graphics")
        return None, 0

    cand_pos, lx, ly, lw, lh = chosen
    if avoid_boxes and cand_pos != candidates[0] and warnings is not None:
        orig_lbl = "top_left" if candidates[0] == "cover_default" else candidates[0]
        warnings.append(f"brand logo relocated from {orig_lbl!r} to {cand_pos!r}{ctx} to avoid overlapping template elements")
    rid = f"rId{10 + len(extra_rels)}"
    extra_rels.append((rid, logo.rel_target))
    xml = _pic_shape(seq, "BrandLogo", rid, lx, ly, lw, lh)
    reserved_right = (lw + 220_000) if (not is_cover and cand_pos == "top_right") else 0
    return xml, reserved_right


def _estimate_fit_font_sz(
    texts: list[str],
    box_w_emu: int,
    box_h_emu: int,
    *,
    base_sz: int,
    min_sz: int = 950,
    line_mult: float = 1.25,
    extra_para_pt: float = 7.0,
) -> int:
    """Step font size down gently when dense text would otherwise overflow a card or container."""
    if not texts or box_w_emu <= 0 or box_h_emu <= 0:
        return base_sz
    w_pt = box_w_emu / 12_700.0
    h_pt = box_h_emu / 12_700.0
    for sz in range(base_sz, min_sz - 1, -50):
        pt = sz / 100.0
        chars_per_line = max(14.0, w_pt / (pt * 0.53))
        total_lines = 0.0
        for t in texts:
            clean_t = _BOLD_SPAN_RE.sub(r"\1", _clean(t))
            total_lines += max(1, math.ceil(len(clean_t) / chars_per_line))
        est_h = total_lines * pt * line_mult + len(texts) * extra_para_pt
        if est_h <= h_pt * 0.96:
            return sz
    return min_sz


def _is_numeric_col(rows: list[list[Any]], col_idx: int) -> bool:
    non_empty = [str(r[col_idx]).strip() for r in rows if col_idx < len(r) and str(r[col_idx]).strip() not in ("", "-", "—", "N/A")]
    if not non_empty:
        return False
    hits = sum(1 for v in non_empty if _NUMERIC_CELL_RE.match(v))
    return hits >= max(1, int(len(non_empty) * 0.7))


def _table_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    table: dict[str, Any],
    theme: DeckTheme,
) -> str:
    raw_rows = list(table.get("rows") or [])
    columns = [
        str(c)
        for c in (
            table.get("columns")
            or table.get("headers")
            or table.get("header")
            or table.get("cols")
            or []
        )
    ]
    if raw_rows and isinstance(raw_rows[0], dict):
        if not columns:
            columns = [str(k) for k in raw_rows[0]]
        raw_rows = [[r.get(c, "") if isinstance(r, dict) else "" for c in columns] for r in raw_rows]
    if not columns and raw_rows:
        columns = [f"Col {i + 1}" for i in range(len(raw_rows[0]))]
    ncols = max(1, len(columns))
    rows: list[list[str]] = [
        [str(v) if v is not None else "" for v in (list(r) + [""] * max(0, ncols - len(r)))[:ncols]]
        for r in raw_rows
    ]

    has_total = bool(table.get("total_row"))
    if not has_total and rows:
        first_last = rows[-1][0].strip().lower()
        if first_last.startswith(("total", "subtotal", "portfolio total", "grand total", "net total")):
            has_total = True

    weights: list[float] = []
    for ci in range(ncols):
        max_len = len(columns[ci])
        for r in rows[:24]:
            max_len = max(max_len, len(r[ci]))
        weights.append(float(max(7, min(32, max_len + 2))))
    w_sum = sum(weights) or 1.0
    col_widths = [int(cx * (w / w_sum)) for w in weights]
    col_widths[-1] += cx - sum(col_widths)
    grid_cols = "".join(f'<a:gridCol w="{w}"/>' for w in col_widths)

    numeric_cols = [_is_numeric_col(rows, ci) for ci in range(ncols)]

    nrows = len(rows)
    if nrows <= 6 and ncols <= 6:
        hdr_sz, body_sz = 1150, 1100
        hdr_h, max_row_h = 420_000, 390_000
    elif nrows <= 10 and ncols <= 8:
        hdr_sz, body_sz = 1050, 1000
        hdr_h, max_row_h = 380_000, 340_000
    else:
        hdr_sz, body_sz = 950, 900
        hdr_h, max_row_h = 340_000, 290_000

    avail_for_rows = max(600_000, cy - hdr_h)
    row_h = min(max_row_h, max(210_000, avail_for_rows // max(1, nrows)))
    if row_h < 250_000:
        body_sz = min(body_sz, 850)
        hdr_sz = min(hdr_sz, 900)

    hdr_font = _esc_attr(theme.heading_font)
    body_font = _esc_attr(theme.body_font)

    def _cell(
        val: str,
        *,
        align: str,
        fill: str,
        fg: str,
        sz: int,
        font_esc: str,
        bold: bool = False,
        top_border: str | None = None,
        bot_border: str | None = None,
    ) -> str:
        b_attr = ' b="1"' if bold else ""
        ln_t = (
            f'<a:lnT w="12700"><a:solidFill><a:srgbClr val="{top_border}"/></a:solidFill></a:lnT>'
            if top_border
            else '<a:lnT><a:noFill/></a:lnT>'
        )
        ln_b = (
            f'<a:lnB w="9525"><a:solidFill><a:srgbClr val="{bot_border}"/></a:solidFill></a:lnB>'
            if bot_border
            else '<a:lnB><a:noFill/></a:lnB>'
        )
        return (
            "<a:tc>"
            '<a:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>'
            f'<a:p><a:pPr algn="{align}"/>'
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{sz}"{b_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{fg}"/></a:solidFill>'
            f'<a:latin typeface="{font_esc}"/><a:cs typeface="{font_esc}"/></a:rPr>'
            f"<a:t>{_esc_text(val)}</a:t>"
            "</a:r></a:p></a:txBody>"
            f'<a:tcPr marL="91440" marR="91440" marT="40000" marB="40000" anchor="ctr">'
            '<a:lnL><a:noFill/></a:lnL><a:lnR><a:noFill/></a:lnR>'
            f"{ln_t}{ln_b}"
            f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
            "</a:tcPr>"
            "</a:tc>"
        )

    tr_xml: list[str] = [
        f'<a:tr h="{hdr_h}">'
        + "".join(
            _cell(
                columns[ci],
                align="r" if numeric_cols[ci] else "l",
                fill=theme.table_hdr_bg,
                fg=theme.table_hdr_fg,
                sz=hdr_sz,
                font_esc=hdr_font,
                bold=True,
                bot_border=theme.accent,
            )
            for ci in range(ncols)
        )
        + "</a:tr>"
    ]
    for ri, row in enumerate(rows):
        is_tot = has_total and ri == nrows - 1
        bg = theme.table_total_bg if is_tot else (theme.table_zebra if ri % 2 == 1 else theme.bg)
        fg = theme.title if is_tot else theme.text
        tr_xml.append(
            f'<a:tr h="{row_h}">'
            + "".join(
                _cell(
                    row[ci],
                    align="r" if numeric_cols[ci] else "l",
                    fill=bg,
                    fg=fg,
                    sz=body_sz,
                    font_esc=body_font,
                    bold=is_tot or (ci == 0 and nrows <= 12),
                    top_border=theme.accent if is_tot else None,
                    bot_border=theme.border,
                )
                for ci in range(ncols)
            )
            + "</a:tr>"
        )

    actual_h = min(cy, hdr_h + nrows * row_h)
    return (
        "<p:graphicFrame>"
        f'<p:nvGraphicFramePr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{actual_h}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_xml)}</a:tbl>'
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )


def shown_decimals(values: list[float], least: int, *, computed: int = 4) -> int:
    """How many decimals show these numbers together without losing digits people act on (0.085, 1.0825)."""
    need, whole = least, 1
    for v in values:
        if not math.isfinite(v):
            continue
        text = f"{v:.6g}"
        if float(text) != float(f"{v:.12g}"):
            text = f"{v:.{computed}g}"
        need = max(need, -int(Decimal(text).as_tuple().exponent))
        whole = max(whole, len(str(int(abs(v)))))
    return max(least, min(need, 9 - whole))


def _fmt_val(v: float, prefix: str = "", suffix: str = "") -> str:
    if abs(v - round(v)) < 1e-6:
        num = f"{round(v):,}"
    elif abs(v) >= 100:
        num = f"{v:,.1f}"
    else:
        num = f"{v:,.{shown_decimals([v], 2)}f}".rstrip("0").rstrip(".")
    return f"{prefix}{num}{suffix}"


_CHART_NUMBER_RE = re.compile(r"(\()?\s*([-−+]?)\s*[$€£¥]?\s*([-−]?)((?:\d[\d,]*)?(?:\.\d+)?)\s*%?\s*(\))?")


def _chart_number(v: Any) -> float | None:
    """A chart's value. None for one that is missing or can't be read: it is left out, never drawn as zero."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, str):
        m = _CHART_NUMBER_RE.fullmatch(v.strip())
        if not m or not m[4] or bool(m[1]) != bool(m[5]):
            return None
        n = float(m[4].replace(",", ""))
        return -n if m[1] or "-" in m[2] + m[3] or "−" in m[2] + m[3] else n
    try:
        n = float(v)
    except (TypeError, ValueError):
        return None
    return n if math.isfinite(n) else None


_BRAND_FONT_DIR: str | None = None
_BRAND_FONT_FAMILIES: dict[str, str] = {}


def _register_brand_fonts(custom_fonts: list[tuple[str, bytes]] | None, fm: Any) -> list[str]:
    """Register validated TTF/OTF brand fonts once per process in a persistent temp dir so matplotlib never
    hits missing files or rebuilds its font cache between charts (M7)."""
    global _BRAND_FONT_DIR
    if not custom_fonts:
        return []
    font_chain: list[str] = []
    if _BRAND_FONT_DIR is None or not os.path.isdir(_BRAND_FONT_DIR):
        _BRAND_FONT_DIR = tempfile.mkdtemp(prefix="conclave-brand-fonts-")
        atexit.register(shutil.rmtree, _BRAND_FONT_DIR, True)
    for _fname, fbytes in custom_fonts[:4]:
        if not isinstance(fbytes, (bytes, bytearray)) or not fbytes:
            continue
        raw = bytes(fbytes)
        digest = hashlib.sha256(raw).hexdigest()[:24]
        cached = _BRAND_FONT_FAMILIES.get(digest)
        if cached is not None:
            if cached and cached not in font_chain:
                font_chain.append(cached)
            continue
        try:
            ext = validate_font_bytes(raw)
            fp = os.path.join(_BRAND_FONT_DIR, f"brand_{digest}{ext}")
            if not os.path.exists(fp):
                with open(fp, "wb") as fh:
                    fh.write(raw)
            fm.fontManager.addfont(fp)
            fam = fm.FontProperties(fname=fp).get_name() or ""
            _BRAND_FONT_FAMILIES[digest] = fam
            if fam and fam not in font_chain:
                font_chain.append(fam)
        except Exception:  # noqa: BLE001
            _BRAND_FONT_FAMILIES[digest] = ""
    return font_chain


def _render_chart_png(
    chart: dict[str, Any],
    width_emu: int,
    height_emu: int,
    theme: DeckTheme,
    *,
    custom_fonts: list[tuple[str, bytes]] | None = None,
) -> bytes | None:
    """Render a crisp 220-DPI deterministic matplotlib PNG matched to the active corporate palette & fonts."""
    try:
        os.environ.setdefault("MPLCONFIGDIR", "/tmp/conclave-mpl")
        import matplotlib

        matplotlib.use("Agg")
        import matplotlib.font_manager as fm
        import matplotlib.pyplot as plt
    except Exception:  # noqa: BLE001
        return None

    from .sandbox_helpers import waterfall_totals

    marks: list[bool | None] = []
    ctype = str(chart.get("type") or "bar").strip().lower().replace("-", "_")
    labels = [str(x) for x in (chart.get("labels") or chart.get("categories") or [])]
    raw_series = list(chart.get("series") or [])
    if not raw_series and chart.get("values"):
        raw_series = [{"name": str(chart.get("series_name") or "Value"), "values": chart["values"]}]
    if not raw_series and isinstance(chart.get("data"), list) and chart["data"]:
        rows = chart["data"]
        x_key = str(chart.get("xKey") or chart.get("x_key") or "")
        if not x_key and isinstance(rows[0], dict):
            x_key = next((k for k, v in rows[0].items() if isinstance(v, str)), "")
        if x_key:
            labels = [str(r.get(x_key, "")) for r in rows if isinstance(r, dict)]
            marks = [
                None if m is None else bool(m)
                for m in (r.get("isTotal", r.get("is_total")) for r in rows if isinstance(r, dict))
            ]
            dict_rows = [r for r in rows if isinstance(r, dict)]
            num_keys = [
                k
                for k in dict.fromkeys(k for r in dict_rows for k in r)
                if k != x_key
                and k not in ("isTotal", "is_total")
                and any(isinstance(r.get(k), (int, float)) and not isinstance(r.get(k), bool) for r in dict_rows)
            ]
            raw_series = [{"name": k, "values": [r.get(k) for r in dict_rows]} for k in num_keys]

    if not labels or not raw_series:
        return None

    prefix = str(chart.get("value_prefix") or chart.get("valuePrefix") or "")
    suffix = str(chart.get("value_suffix") or chart.get("valueSuffix") or "")
    ctitle = str(chart.get("title") or "").strip()

    w_in = max(3.6, width_emu / 914_400.0)
    h_in = max(2.2, height_emu / 914_400.0)
    bg_c = f"#{theme.bg}"
    fg_c = f"#{theme.text}"
    muted_c = f"#{theme.muted}"
    grid_c = f"#{theme.border}"
    palette = [f"#{c}" for c in theme.chart_palette]

    font_chain = _register_brand_fonts(custom_fonts, fm)

    for f_cand in (theme.body_font, theme.heading_font, "DejaVu Sans", "Arial", "Helvetica"):
        if f_cand and f_cand not in font_chain:
            font_chain.append(f_cand)

    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=220)
    try:
        fig.patch.set_facecolor(bg_c)
        ax.set_facecolor(bg_c)
        plt.rcParams["font.sans-serif"] = font_chain

        series_clean: list[tuple[str, list[float | None], str]] = []
        for idx, s in enumerate(raw_series):
            if not isinstance(s, dict):
                continue
            vals = [_chart_number(v) for v in (s.get("values") or [])[: len(labels)]]
            vals += [None] * (len(labels) - len(vals))
            clr = str(s.get("color") or "").lstrip("#")
            color_hex = f"#{clr}" if re.fullmatch(r"[0-9A-Fa-f]{6}", clr) else palette[idx % len(palette)]
            series_clean.append((str(s.get("name") or f"Series {idx + 1}"), vals, color_hex))

        every = [v for _, vs, _ in series_clean for v in vs if v is not None]
        if not every:
            return None

        if ctype in ("donut", "pie"):
            _, vals, _ = series_clean[0]
            pos_pairs = [(lbl, max(0.0, v)) for lbl, v in zip(labels, vals) if v is not None and v > 0]
            if not pos_pairs:
                return None
            p_labels, p_vals = zip(*pos_pairs)
            total = sum(p_vals) or 1.0
            colors = [palette[i % len(palette)] for i in range(len(p_vals))]
            wedge_props = {"width": 0.42 if ctype == "donut" else 1.0, "edgecolor": bg_c, "linewidth": 2.2}
            wedges, _ = ax.pie(
                p_vals,
                colors=colors,
                startangle=90,
                counterclock=False,
                wedgeprops=wedge_props,
            )
            legend_labels = [
                f"{lbl}  ({_fmt_val(v, prefix, suffix)} · {v / total * 100:.1f}%)"
                for lbl, v in zip(p_labels, p_vals)
            ]
            ax.legend(
                wedges,
                legend_labels,
                loc="center left",
                bbox_to_anchor=(0.98, 0.5),
                frameon=False,
                fontsize=9.5,
                labelcolor=fg_c,
            )
            if ctype == "donut":
                ax.text(
                    0,
                    0.06,
                    _fmt_val(total, prefix, suffix),
                    ha="center",
                    va="center",
                    fontsize=15,
                    fontweight="bold",
                    color=f"#{theme.title}",
                )
                ax.text(0, -0.14, "Total", ha="center", va="center", fontsize=8.5, color=muted_c)
            ax.set_aspect("equal")
        else:
            x_idx = list(range(len(labels)))
            if ctype in ("horizontal_bar", "hbar"):
                n_s = len(series_clean)
                bar_h = 0.66 / max(1, n_s)
                lo, hi = min(0.0, *every), max(0.0, *every)
                span = (hi - lo) or 1.0
                for si, (sname, vals, clr) in enumerate(series_clean):
                    given = [(i + (si - (n_s - 1) / 2) * bar_h, v) for i, v in enumerate(vals) if v is not None]
                    ax.barh([o for o, _ in given], [v for _, v in given], height=bar_h * 0.9, label=sname, color=clr, zorder=3)
                    for o, v in given:
                        ax.text(
                            v + span * (0.015 if v >= 0 else -0.015),
                            o,
                            _fmt_val(v, prefix, suffix),
                            va="center",
                            ha="left" if v >= 0 else "right",
                            fontsize=8.5,
                            fontweight="bold",
                            color=fg_c,
                        )
                ax.set_yticks(x_idx)
                ax.set_yticklabels([lbl[:26] for lbl in labels], fontsize=9, color=fg_c)
                ax.grid(axis="x", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
                ax.set_ylim(len(labels) - 0.5, -0.5)
                ax.set_xlim(lo - span * 0.22 if lo < 0 else 0, hi + span * 0.22 if hi > 0 or lo == 0 else 0)
                if lo < 0:
                    ax.axvline(0, color=muted_c, linewidth=0.9, zorder=4)
                ax.xaxis.set_visible(False)
            elif ctype == "stacked_bar":
                tops, lows = [0.0] * len(labels), [0.0] * len(labels)
                for sname, given, clr in series_clean:
                    vals = [v or 0.0 for v in given]
                    starts = [t if v >= 0 else low for t, low, v in zip(tops, lows, vals)]
                    at = [i for i in x_idx if given[i] is not None]
                    ax.bar(at, [vals[i] for i in at], width=0.56, bottom=[starts[i] for i in at], label=sname, color=clr, zorder=3)
                    tops = [t + max(v, 0.0) for t, v in zip(tops, vals)]
                    lows = [low + min(v, 0.0) for low, v in zip(lows, vals)]
                if min(lows) < 0:
                    ax.axhline(0, color=muted_c, linewidth=0.9, zorder=4)
                for i, (top, low) in enumerate(zip(tops, lows)):
                    if all(vs[i] is None for _, vs, _ in series_clean):
                        continue
                    tot = top + low
                    ax.text(
                        i,
                        top + (max(tops or [1]) * 0.02),
                        _fmt_val(tot, prefix, suffix),
                        ha="center",
                        va="bottom",
                        fontsize=8.5,
                        fontweight="bold",
                        color=fg_c,
                    )
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:16] for lbl in labels], fontsize=9, color=fg_c, rotation=18 if len(labels) > 6 else 0)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
                ax.set_xlim(-0.6, len(labels) - 0.4)
                ax.set_ylim(min(lows or [0.0]) * 1.18, (max(tops or [1.0]) or -min(lows) * 0.15 or 1.0) * 1.18)
            elif ctype == "waterfall":
                _, steps, _ = series_clean[0]
                vals = [v or 0.0 for v in steps]
                n_v = len(vals)
                given = chart.get("totals")
                if isinstance(given, list):
                    totals = {i + n_v if i < 0 else i for i in given if isinstance(i, int) and -n_v <= i < n_v}
                else:
                    totals = waterfall_totals(labels, vals, marks)
                running = 0.0
                for i, v in enumerate(vals):
                    if steps[i] is None:
                        continue
                    if i in totals:
                        bot, h = 0.0, v
                        clr = palette[0] if i == 0 else f"#{theme.table_hdr_bg}"
                        running = v
                    else:
                        bot = running if v >= 0 else running + v
                        h = abs(v)
                        clr = f"#{theme.positive}" if v >= 0 else f"#{theme.negative}"
                        running += v
                    ax.bar(i, h, bottom=bot, width=0.56, color=clr, zorder=3)
                    top_y = bot + h
                    lbl_s = ("+" if v > 0 and i not in totals else "") + _fmt_val(v, prefix, suffix)
                    ax.text(i, top_y + (max(abs(x) for x in vals) or 1.0) * 0.02, lbl_s, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=fg_c)
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:15] for lbl in labels], fontsize=9, color=fg_c)
                ax.set_xlim(-0.6, len(labels) - 0.4)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
            elif ctype in ("line", "area"):
                for sname, given, clr in series_clean:
                    vals = [math.nan if v is None else v for v in given]
                    ax.plot(x_idx, vals, marker="o", linewidth=2.4, markersize=5.5, label=sname, color=clr, zorder=4)
                    if ctype == "area":
                        ax.fill_between(x_idx, vals, alpha=0.14, color=clr, zorder=2)
                    if len(series_clean) <= 2 and len(labels) <= 8:
                        for i, v in enumerate(given):
                            if v is None:
                                continue
                            ax.text(i, v, f" {_fmt_val(v, prefix, suffix)}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=fg_c)
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:15] for lbl in labels], fontsize=9, color=fg_c)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
            else:
                n_s = len(series_clean)
                bar_w = 0.66 / max(1, n_s)
                max_v, min_v = max(every), min(every)
                span = max(1.0, max_v - min(0.0, min_v))
                for si, (sname, vals, clr) in enumerate(series_clean):
                    given = [(i + (si - (n_s - 1) / 2) * bar_w, v) for i, v in enumerate(vals) if v is not None]
                    ax.bar([o for o, _ in given], [v for _, v in given], width=bar_w * 0.9, label=sname, color=clr, zorder=3)
                    if len(labels) * n_s <= 14:
                        for o, v in given:
                            y_pos = v + span * 0.02 if v >= 0 else v - span * 0.04
                            ax.text(
                                o,
                                y_pos,
                                _fmt_val(v, prefix, suffix),
                                ha="center",
                                va="bottom" if v >= 0 else "top",
                                fontsize=8,
                                fontweight="bold",
                                color=fg_c,
                            )
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:16] for lbl in labels], fontsize=9, color=fg_c, rotation=18 if len(labels) > 6 else 0)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
                ax.set_xlim(-0.6, len(labels) - 0.4)
                ax.set_ylim(min(0.0, min_v * 1.18), max_v * 1.18 if max_v > 0 else (1.0 if min_v >= 0 else span * 0.06))

            for spine in ("top", "right"):
                ax.spines[spine].set_visible(False)
            for spine in ("left", "bottom"):
                ax.spines[spine].set_color(grid_c)
                ax.spines[spine].set_linewidth(0.8)
            ax.tick_params(colors=muted_c, labelsize=8.5, length=0)
            if len(series_clean) > 1:
                ax.legend(
                    loc="lower left",
                    bbox_to_anchor=(-0.01, 1.02),
                    ncol=min(4, len(series_clean)),
                    frameon=False,
                    fontsize=9,
                    labelcolor=fg_c,
                    borderaxespad=0.0,
                )

        if ctitle:
            if ctype in ("donut", "pie"):
                fig.suptitle(ctitle, x=0.04, y=0.96, ha="left", fontsize=11.5, fontweight="bold", color=f"#{theme.title}")
            else:
                ax.set_title(ctitle, fontsize=11.5, fontweight="bold", color=f"#{theme.title}", loc="left", pad=30 if len(series_clean) > 1 else 12)

        if ctitle and ctype in ("donut", "pie"):
            fig.tight_layout(pad=0.6, rect=[0.0, 0.0, 1.0, 0.90])
        else:
            fig.tight_layout(pad=0.6)
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=220, facecolor=bg_c, metadata={"Software": ""})
        return buf.getvalue()
    except Exception:  # noqa: BLE001
        return None
    finally:
        plt.close(fig)


def _normalize_section(raw: dict[str, Any]) -> dict[str, Any]:
    """Forgivingly normalize common LLM section schemas including corporate icons, timelines, layouts & clones."""
    if not isinstance(raw, dict):
        return {
            "heading": "Overview",
            "subtitle": "",
            "kicker": "",
            "layout": "",
            "layout_low": "",
            "override_bg": None,
            "text": "",
            "bullets": [str(raw)],
            "metrics": [],
            "columns": [],
            "icon_items": [],
            "steps": [],
            "table": None,
            "chart": None,
            "callout": None,
            "image": None,
            "clone_slide": None,
            "replacements": None,
            "shape_updates": None,
            "table_updates": None,
            "notes": None,
        }

    heading = str(
        raw.get("heading")
        or raw.get("title")
        or raw.get("slide_title")
        or raw.get("name")
        or ""
    ).strip()
    subtitle = str(raw.get("subtitle") or raw.get("takeaway") or raw.get("subhead") or "").strip()
    kicker = str(raw.get("kicker") or raw.get("category") or raw.get("eyebrow") or raw.get("tag") or "").strip()
    raw_layout = raw.get("layout") if raw.get("layout") is not None else raw.get("layout_name")
    if raw_layout is None and raw.get("layout_index") is not None:
        raw_layout = raw.get("layout_index")
    layout_val: str | int = raw_layout if isinstance(raw_layout, int) else str(raw_layout or "").strip()
    layout_low = str(layout_val).lower()
    text = str(raw.get("text") or raw.get("body") or raw.get("summary") or raw.get("paragraph") or "").strip()
    notes = str(raw.get("notes") or raw.get("speaker_notes") or "").strip() or None

    raw_bullets = raw.get("bullets") or raw.get("points") or raw.get("highlights")
    bullets: list[str] = []
    if isinstance(raw_bullets, list):
        bullets = [str(b).strip() for b in raw_bullets if str(b).strip()]
    elif isinstance(raw_bullets, str) and raw_bullets.strip():
        bullets = [ln.lstrip("•-* ").strip() for ln in raw_bullets.splitlines() if ln.strip()]

    metrics: list[dict[str, Any]] = []
    raw_metrics = raw.get("metrics") or raw.get("kpis") or raw.get("stats")
    if isinstance(raw_metrics, list):
        metrics = [m for m in raw_metrics if isinstance(m, dict) and (m.get("value") is not None or m.get("label"))]

    columns: list[dict[str, Any]] = []
    raw_cols = raw.get("columns") or raw.get("panels")
    if isinstance(raw_cols, list):
        columns = [c for c in raw_cols if isinstance(c, dict)]

    # Icon grid items (`icon_items` or `items` of dicts with icons/headings)
    icon_items: list[dict[str, Any]] = []
    raw_items = raw.get("icon_items") if raw.get("icon_items") is not None else raw.get("items")
    if isinstance(raw_items, list) and raw_items:
        if all(isinstance(x, str) for x in raw_items) and not bullets:
            bullets = [x.strip() for x in raw_items if x.strip()]
        elif all(isinstance(x, dict) for x in raw_items):
            if layout_low in ("icon_grid", "icons", "pillars", "features", "capabilities") or any(
                x.get("icon") for x in raw_items
            ):
                icon_items = raw_items
            elif not columns:
                columns = raw_items

    # Process / timeline steps
    steps: list[dict[str, Any]] = []
    raw_steps = raw.get("steps") or raw.get("timeline") or raw.get("milestones")
    if isinstance(raw_steps, list):
        steps = [s for s in raw_steps if isinstance(s, dict)]

    raw_cards = raw.get("cards")
    if isinstance(raw_cards, list) and raw_cards:
        if all(isinstance(c, dict) and c.get("value") is not None for c in raw_cards):
            metrics = metrics or raw_cards
        elif all(isinstance(c, dict) and c.get("icon") for c in raw_cards) and len(raw_cards) >= 4:
            icon_items = icon_items or raw_cards
        elif all(isinstance(c, dict) for c in raw_cards):
            columns = columns or raw_cards

    raw_content = raw.get("content")
    if raw_content is not None and not (bullets or text or metrics or columns or icon_items or steps):
        if isinstance(raw_content, str) and raw_content.strip():
            text = raw_content.strip()
        elif isinstance(raw_content, list) and raw_content:
            if all(isinstance(x, str) for x in raw_content):
                bullets = [x.strip() for x in raw_content if x.strip()]
            elif all(isinstance(x, dict) and x.get("value") is not None for x in raw_content):
                metrics = raw_content
            elif all(isinstance(x, dict) for x in raw_content):
                columns = raw_content

    table = raw.get("table") if isinstance(raw.get("table"), dict) else None
    chart = raw.get("chart") if isinstance(raw.get("chart"), dict) else None
    callout = raw.get("callout")
    image = raw.get("image") if isinstance(raw.get("image"), dict) else None
    clone_slide = raw.get("clone_slide") if isinstance(raw.get("clone_slide"), int) and not isinstance(raw.get("clone_slide"), bool) else None

    return {
        "heading": heading or ("Section" if layout_low == "section" else "Key Highlights"),
        "subtitle": subtitle,
        "kicker": kicker,
        "layout": layout_val,
        "layout_low": layout_low,
        "text": text,
        "bullets": bullets,
        "metrics": metrics,
        "columns": columns,
        "icon_items": icon_items,
        "steps": steps,
        "table": table,
        "chart": chart,
        "callout": callout,
        "image": image,
        "clone_slide": clone_slide,
        "replacements": raw.get("replacements"),
        "shape_updates": raw.get("shape_updates"),
        "table_updates": raw.get("table_updates"),
        "notes": notes,
        "override_bg": normalize_hex(raw.get("override_bg") or raw.get("background")),
    }


@dataclass
class PackIconContext:
    """Carries a corporate slide pack's harvested accessible icons so any slide component can clone them natively."""

    src_parts: dict[str, bytes]
    icons: list[HarvestedIcon]
    media_cache: dict[str, str] = field(default_factory=dict)
    used_icons: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def _next_extra_rid(extra_rels: list[tuple[str, str]]) -> str:
    used = {r for r, _ in extra_rels}
    n = 10 + len(extra_rels)
    while f"rId{n}" in used:
        n += 1
    return f"rId{n}"


def _make_rid_alloc(extra_rels: list[tuple[str, str]]) -> Callable[[], str]:
    used = {r for r, _ in extra_rels}
    nxt = [10 + len(extra_rels)]

    def _alloc() -> str:
        while f"rId{nxt[0]}" in used:
            nxt[0] += 1
        rid = f"rId{nxt[0]}"
        used.add(rid)
        nxt[0] += 1
        return rid

    return _alloc


def _emit_icon_shapes(
    seq: _ShapeSeq,
    raw_icon: Any,
    x: int,
    y: int,
    size: int,
    *,
    color: str,
    badge_fill: str | None = None,
    name_prefix: str = "Icon",
    fallback_builtin: str | None = None,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    """Render an icon preferring the active corporate slide pack's harvested accessible icons first,
    then gracefully falling back to the built-in offline DrawingML vector icon library (emitting a warning
    when an explicit `pack:`/`corp:`/`brand:`/`template:` icon misses, M6)."""
    raw_s = str(raw_icon).strip() if isinstance(raw_icon, str) else ""
    explicit_pack = raw_s.lower().startswith(("pack:", "corp:", "brand:", "template:"))
    if (
        raw_s
        and pack_icon_ctx is not None
        and pack_icon_ctx.icons
        and extra_rels is not None
        and media_out is not None
        and media_counter is not None
    ):
        matched = match_harvested_icon(pack_icon_ctx.icons, raw_s)
        if matched is not None:
            pad = int(size * 0.14) if badge_fill else 0
            cloned = clone_harvested_icon_xml(
                pack_icon_ctx.src_parts,
                matched,
                x_emu=x + pad,
                y_emu=y + pad,
                w_emu=max(10_000, size - 2 * pad),
                h_emu=max(10_000, size - 2 * pad),
                next_shape_id_fn=seq.next,
                next_rel_id_fn=_make_rid_alloc(extra_rels),
                media_out=media_out,
                media_counter=media_counter,
                media_cache=pack_icon_ctx.media_cache,
            )
            if cloned is not None:
                ic_xml, added_rels = cloned
                extra_rels.extend(added_rels)
                if matched.icon_id not in pack_icon_ctx.used_icons:
                    pack_icon_ctx.used_icons.append(matched.icon_id)
                out: list[str] = []
                if badge_fill:
                    out.append(_rect_shape(seq, f"{name_prefix}_Bg", x, y, size, size, fill=badge_fill, rounded=True, radius_adj=22000))
                out.append(ic_xml)
                return out

    builtin_name = resolve_icon_name(raw_s) if raw_s else None
    if not builtin_name:
        builtin_name = fallback_builtin
    if explicit_pack:
        msg = (
            f"slide pack icon {raw_s!r} was not found in the active slide pack; "
            + (f"fell back to built-in icon {builtin_name!r}" if builtin_name else "omitted")
        )
        if warnings is not None and msg not in warnings:
            warnings.append(msg)
        if pack_icon_ctx is not None and msg not in pack_icon_ctx.warnings:
            pack_icon_ctx.warnings.append(msg)
    if not builtin_name:
        return []
    return render_icon_shapes(
        seq,
        builtin_name,
        x,
        y,
        size,
        color=color,
        badge_fill=badge_fill,
        name_prefix=name_prefix,
    )


def _render_kpi_strip(
    seq: _ShapeSeq,
    metrics: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
    *,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    cards = metrics[:4]
    if not cards:
        return []
    gap = 180_000
    n = len(cards)
    card_w = (w - gap * (n - 1)) // n
    shapes: list[str] = []
    for i, m in enumerate(cards):
        cx = x + i * (card_w + gap)
        lbl = str(m.get("label") or m.get("title") or m.get("name") or "Metric").upper()
        val = str(m.get("value") if m.get("value") is not None else "—")
        delta = str(m.get("delta") or m.get("change") or m.get("subtext") or m.get("detail") or "").strip()
        tone = _infer_delta_tone(delta, m.get("tone"))
        bar_clr = _tone_color(theme, tone)
        bar_sch = _tone_scheme(theme, tone)
        raw_icon = m.get("icon")

        shapes.append(_rect_shape(seq, f"KpiCard_{i}", cx, y, card_w, h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=5500))
        shapes.append(_rect_shape(seq, f"KpiBar_{i}", cx + 110_000, y, card_w - 220_000, 42_000, fill=bar_clr, fill_scheme=bar_sch, theme=theme))

        r_ins = 120_000
        if raw_icon:
            ic_sz = min(380_000, max(240_000, int(h * 0.28)))
            ic_x = cx + card_w - ic_sz - 120_000
            ic_y = y + 115_000
            ic_clr = f"scheme:{bar_sch}" if (bar_sch and theme.use_scheme_clr) else bar_clr
            ic_shapes = _emit_icon_shapes(
                seq,
                raw_icon,
                ic_x,
                ic_y,
                ic_sz,
                color=ic_clr,
                badge_fill=theme.accent_soft,
                name_prefix=f"KpiIcon_{i}",
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
            if ic_shapes:
                shapes.extend(ic_shapes)
                r_ins = ic_sz + 180_000

        val_sz = 2600 if len(val) <= 9 else (2200 if len(val) <= 13 else 1800)
        paras = [
            _para(lbl, sz=900, color=theme.muted, bold=True, spc_aft=600, parse_bold=False, font=theme.heading_font),
            _para(val, sz=val_sz, color=theme.title, bold=True, spc_aft=400 if delta else 0, parse_bold=False, font=theme.heading_font),
        ]
        if delta:
            d_clr = _tone_color(theme, tone) if tone else theme.muted
            paras.append(_para(delta, sz=1000, color=d_clr, bold=bool(tone), parse_bold=False, font=theme.body_font))
        shapes.append(
            _text_shape(
                seq,
                f"KpiText_{i}",
                cx,
                y + 42_000,
                card_w,
                h - 42_000,
                paras,
                l_ins=140_000,
                r_ins=r_ins,
                t_ins=90_000,
                b_ins=90_000,
                anchor="ctr",
            )
        )
    return shapes


def _render_column_cards(
    seq: _ShapeSeq,
    columns: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
    *,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    cols = columns[:3]
    if not cols:
        return []
    gap = 200_000
    n = len(cols)
    col_w = (w - gap * (n - 1)) // n
    shapes: list[str] = []
    for i, col in enumerate(cols):
        cx = x + i * (col_w + gap)
        hdr = str(col.get("heading") or col.get("title") or col.get("name") or f"Column {i + 1}").strip()
        tone_clr = (
            _tone_color(theme, col.get("tone"))
            if col.get("tone")
            else (theme.accent if i == 0 else theme.chart_palette[i % len(theme.chart_palette)])
        )
        tone_sch = _tone_scheme(theme, col.get("tone")) if (col.get("tone") or i == 0) else None
        body_txt = str(col.get("text") or col.get("body") or col.get("summary") or "").strip()
        raw_b = col.get("bullets") or col.get("items") or col.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []
        raw_icon = col.get("icon")

        shapes.append(_rect_shape(seq, f"ColCard_{i}", cx, y, col_w, h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4000))
        shapes.append(_rect_shape(seq, f"ColAccent_{i}", cx + 95_000, y, col_w - 190_000, 46_000, fill=tone_clr, fill_scheme=tone_sch, theme=theme))

        body_top_y = y + 48_000
        ic_sz = 380_000
        ic_clr = f"scheme:{tone_sch}" if (tone_sch and theme.use_scheme_clr) else tone_clr
        ic_shapes = (
            _emit_icon_shapes(
                seq,
                raw_icon,
                cx + 160_000,
                y + 150_000,
                ic_sz,
                color=ic_clr,
                badge_fill=theme.accent_soft,
                name_prefix=f"ColIcon_{i}",
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
            if raw_icon
            else []
        )
        if ic_shapes:
            shapes.extend(ic_shapes)
            shapes.append(
                _text_shape(
                    seq,
                    f"ColHdr_{i}",
                    cx + 160_000 + ic_sz + 120_000,
                    y + 145_000,
                    max(400_000, col_w - 320_000 - ic_sz - 120_000),
                    400_000,
                    [_para(hdr, sz=1400, color=theme.title, bold=True, parse_bold=False, font=theme.heading_font)],
                    anchor="ctr",
                )
            )
            body_top_y = y + 600_000
            paras: list[str] = []
        else:
            paras = [_para(hdr, sz=1400, color=theme.title, bold=True, spc_aft=900, parse_bold=False, font=theme.heading_font)]

        all_lines = ([body_txt] if body_txt else []) + bullets
        body_avail_h = max(600_000, (y + h) - body_top_y - (260_000 if not ic_shapes else 160_000))
        b_sz = _estimate_fit_font_sz(
            all_lines,
            col_w - 330_000,
            body_avail_h,
            base_sz=1200 if len(bullets) <= 5 else 1100,
            min_sz=900,
        )
        if body_txt:
            paras.append(_para(body_txt, sz=b_sz, color=theme.text, bold_color=theme.title, spc_aft=800, ln_spc_pct=122_000, font=theme.body_font))
        for b in bullets:
            paras.append(
                _para(
                    b,
                    sz=b_sz,
                    color=theme.text,
                    bold_color=theme.title,
                    spc_aft=600,
                    ln_spc_pct=118_000,
                    bullet_color=tone_clr,
                    bullet_scheme=tone_sch,
                    font=theme.body_font,
                    theme=theme,
                )
            )
        shapes.append(
            _text_shape(
                seq,
                f"ColBody_{i}",
                cx,
                body_top_y,
                col_w,
                max(300_000, (y + h) - body_top_y),
                paras,
                l_ins=170_000,
                r_ins=160_000,
                t_ins=140_000 if not ic_shapes else 60_000,
                b_ins=120_000,
                anchor="t",
            )
        )
    return shapes


def _render_icon_grid(
    seq: _ShapeSeq,
    items: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
    *,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    """Render a 2–6 card executive icon grid (2x1, 3x1, 4x1, 2x2, 3x2) with themed vector or corporate pack icons."""
    cards = items[:6]
    if not cards:
        return []
    n = len(cards)
    if n <= 3:
        cols_n, rows_n = n, 1
    elif n == 4:
        cols_n, rows_n = 2, 2
    else:
        cols_n, rows_n = 3, 2

    gap_x = 200_000
    gap_y = 200_000
    card_w = (w - gap_x * (cols_n - 1)) // cols_n
    card_h = (h - gap_y * (rows_n - 1)) // rows_n
    shapes: list[str] = []

    for idx, item in enumerate(cards):
        ri = idx // cols_n
        ci = idx % cols_n
        cx = x + ci * (card_w + gap_x)
        cy = y + ri * (card_h + gap_y)

        hdr = str(item.get("heading") or item.get("title") or item.get("label") or f"Pillar {idx + 1}").strip()
        desc = str(item.get("text") or item.get("body") or item.get("description") or "").strip()
        raw_b = item.get("bullets") or item.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []
        tone_clr = (
            _tone_color(theme, item.get("tone"))
            if item.get("tone")
            else (theme.accent if idx % 2 == 0 else theme.chart_palette[idx % len(theme.chart_palette)])
        )
        tone_sch = _tone_scheme(theme, item.get("tone")) if (item.get("tone") or idx == 0) else None
        raw_icon = item.get("icon") or hdr
        fallback_ic = resolve_icon_name(hdr) or "layers"

        shapes.append(_rect_shape(seq, f"GridCard_{idx}", cx, cy, card_w, card_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4500))
        shapes.append(_rect_shape(seq, f"GridBar_{idx}", cx + 90_000, cy, card_w - 180_000, 40_000, fill=tone_clr, fill_scheme=tone_sch, theme=theme))

        ic_sz = min(440_000, max(300_000, int(card_h * 0.24)))
        ic_clr = f"scheme:{tone_sch}" if (tone_sch and theme.use_scheme_clr) else tone_clr
        shapes.extend(
            _emit_icon_shapes(
                seq,
                raw_icon,
                cx + 160_000,
                cy + 150_000,
                ic_sz,
                color=ic_clr,
                badge_fill=theme.accent_soft,
                name_prefix=f"GridIcon_{idx}",
                fallback_builtin=fallback_ic,
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
        )

        # Place heading alongside icon in 2-row compact mode, or below icon in tall single-row mode
        if rows_n == 2:
            shapes.append(
                _text_shape(
                    seq,
                    f"GridHdr_{idx}",
                    cx + 160_000 + ic_sz + 120_000,
                    cy + 145_000,
                    max(400_000, card_w - 300_000 - ic_sz - 120_000),
                    ic_sz + 40_000,
                    [_para(hdr, sz=1300, color=theme.title, bold=True, parse_bold=False, font=theme.heading_font)],
                    anchor="ctr",
                )
            )
            text_y = cy + 160_000 + ic_sz + 80_000
            paras: list[str] = []
        else:
            text_y = cy + 160_000 + ic_sz + 120_000
            paras = [_para(hdr, sz=1400, color=theme.title, bold=True, spc_aft=700, parse_bold=False, font=theme.heading_font)]

        body_h = max(400_000, (cy + card_h) - text_y - 110_000)
        fit_sz = _estimate_fit_font_sz(
            ([desc] if desc else []) + bullets,
            card_w - 300_000,
            body_h,
            base_sz=1150 if rows_n == 2 else 1200,
            min_sz=900,
        )
        if desc:
            paras.append(_para(desc, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=550, ln_spc_pct=120_000, font=theme.body_font))
        for b in bullets:
            paras.append(_para(b, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=450, ln_spc_pct=116_000, bullet_color=tone_clr, bullet_scheme=tone_sch, font=theme.body_font, theme=theme))
        shapes.append(
            _text_shape(
                seq,
                f"GridBody_{idx}",
                cx,
                text_y,
                card_w,
                max(300_000, (cy + card_h) - text_y),
                paras,
                l_ins=160_000,
                r_ins=150_000,
                t_ins=40_000,
                b_ins=110_000,
                anchor="t",
            )
        )
    return shapes


def _render_process_steps(
    seq: _ShapeSeq,
    steps: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
    *,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    """Render a 2–5 stage horizontal executive process or milestone timeline."""
    stages = steps[:5]
    if not stages:
        return []
    n = len(stages)
    gap = 160_000
    col_w = (w - gap * (n - 1)) // n
    node_sz = 520_000
    node_y = y + 80_000
    track_y = node_y + node_sz // 2 - 14_000
    shapes: list[str] = []

    # Connecting horizontal track line across milestone centers
    if n > 1:
        first_cx = x + col_w // 2
        last_cx = x + (n - 1) * (col_w + gap) + col_w // 2
        shapes.append(_rect_shape(seq, "ProcessTrack", first_cx, track_y, max(100_000, last_cx - first_cx), 28_000, fill=theme.border))

    card_y = node_y + node_sz + 180_000
    card_h = max(1_200_000, (y + h) - card_y)

    for i, st in enumerate(stages):
        cx = x + i * (col_w + gap)
        center_x = cx + col_w // 2
        node_x = center_x - node_sz // 2
        tone_clr = (
            _tone_color(theme, st.get("tone"))
            if st.get("tone")
            else (theme.accent if i == 0 else theme.chart_palette[i % len(theme.chart_palette)])
        )
        tone_sch = _tone_scheme(theme, st.get("tone")) if (st.get("tone") or i == 0) else None
        raw_icon = st.get("icon")
        num_lbl = str(st.get("number") or st.get("phase") or f"{i + 1:02d}")[:6]
        date_lbl = str(st.get("date") or st.get("timeframe") or st.get("timing") or "").strip()
        hdr = str(st.get("heading") or st.get("title") or st.get("label") or f"Phase {i + 1}").strip()
        desc = str(st.get("text") or st.get("body") or st.get("description") or "").strip()
        raw_b = st.get("bullets") or st.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []

        node_fg = "FFFFFF" if contrast_ratio("FFFFFF", tone_clr) >= contrast_ratio("0F172A", tone_clr) else "0F172A"
        ic_pad = int(node_sz * 0.24)
        ic_shapes = (
            _emit_icon_shapes(
                seq,
                raw_icon,
                node_x + ic_pad,
                node_y + ic_pad,
                node_sz - 2 * ic_pad,
                color=node_fg,
                name_prefix=f"StepIcon_{i}",
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
            if raw_icon
            else []
        )
        if ic_shapes:
            shapes.append(_ellipse_shape(seq, f"StepNode_{i}", node_x, node_y, node_sz, node_sz, fill=tone_clr, fill_scheme=tone_sch, theme=theme))
            shapes.extend(ic_shapes)
        else:
            shapes.append(
                _ellipse_shape(
                    seq,
                    f"StepNode_{i}",
                    node_x,
                    node_y,
                    node_sz,
                    node_sz,
                    fill=tone_clr,
                    fill_scheme=tone_sch,
                    paragraphs_xml=[_para(num_lbl, sz=1300, color=node_fg, bold=True, align="ctr", parse_bold=False, font=theme.heading_font)],
                    theme=theme,
                )
            )

        shapes.append(_rect_shape(seq, f"StepCard_{i}", cx, card_y, col_w, card_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4500))
        shapes.append(_rect_shape(seq, f"StepBar_{i}", cx + 70_000, card_y, col_w - 140_000, 42_000, fill=tone_clr, fill_scheme=tone_sch, theme=theme))

        paras: list[str] = []
        if date_lbl:
            paras.append(_para(date_lbl.upper(), sz=850, color=tone_clr, bold=True, spc_aft=350, parse_bold=False, font=theme.heading_font, scheme_slot=tone_sch, theme=theme))
        paras.append(_para(hdr, sz=1250 if n <= 4 else 1150, color=theme.title, bold=True, spc_aft=650, parse_bold=False, font=theme.heading_font))

        fit_sz = _estimate_fit_font_sz(
            ([desc] if desc else []) + bullets,
            col_w - 260_000,
            max(500_000, card_h - 680_000),
            base_sz=1100 if n <= 4 else 1000,
            min_sz=850,
        )
        if desc:
            paras.append(_para(desc, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=550, ln_spc_pct=118_000, font=theme.body_font))
        for b in bullets:
            paras.append(_para(b, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=450, ln_spc_pct=116_000, bullet_color=tone_clr, bullet_scheme=tone_sch, font=theme.body_font, theme=theme))

        shapes.append(
            _text_shape(
                seq,
                f"StepBody_{i}",
                cx,
                card_y + 44_000,
                col_w,
                card_h - 44_000,
                paras,
                l_ins=130_000,
                r_ins=130_000,
                t_ins=120_000,
                b_ins=110_000,
                anchor="t",
            )
        )
    return shapes


def _render_callout(
    seq: _ShapeSeq,
    callout: Any,
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
    *,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    if isinstance(callout, dict):
        title = str(callout.get("title") or callout.get("label") or "").strip()
        text = str(callout.get("text") or callout.get("body") or "").strip()
        tone = callout.get("tone")
        tone_clr = _tone_color(theme, tone)
        tone_sch = _tone_scheme(theme, tone)
        raw_ic = callout.get("icon")
        if raw_ic is False:
            icon_req: str | None = None
        elif isinstance(raw_ic, str) and raw_ic.strip():
            icon_req = raw_ic.strip()
        else:
            t_low = str(tone or "").strip().lower()
            icon_req = {
                "positive": "check_circle",
                "good": "check_circle",
                "warning": "alert_triangle",
                "warn": "alert_triangle",
                "caution": "alert_triangle",
                "negative": "alert_circle",
                "risk": "alert_triangle",
                "alert": "alert_circle",
            }.get(t_low)
    else:
        title, text, tone_clr, tone_sch, icon_req = "Key Takeaway", str(callout).strip(), theme.accent, _tone_scheme(theme, None), None
    if not text:
        return []
    line = f"**{title}:** {text}" if title else text
    shapes = [
        _rect_shape(seq, "CalloutBg", x, y, w, h, fill=theme.accent_soft, border=theme.border, rounded=True, radius_adj=5000),
        _rect_shape(seq, "CalloutStripe", x + 32_000, y + 72_000, 48_000, h - 144_000, fill=tone_clr, fill_scheme=tone_sch, theme=theme),
    ]
    text_x = x + 92_000
    if icon_req:
        ic_sz = min(300_000, max(210_000, int(h * 0.44)))
        ic_x = x + 135_000
        ic_y = y + (h - ic_sz) // 2
        ic_clr = f"scheme:{tone_sch}" if (tone_sch and theme.use_scheme_clr) else tone_clr
        ic_shapes = _emit_icon_shapes(
            seq,
            icon_req,
            ic_x,
            ic_y,
            ic_sz,
            color=ic_clr,
            name_prefix="CalloutIcon",
            pack_icon_ctx=pack_icon_ctx,
            extra_rels=extra_rels,
            media_out=media_out,
            media_counter=media_counter,
            warnings=warnings,
        )
        if ic_shapes:
            shapes.extend(ic_shapes)
            text_x = ic_x + ic_sz + 85_000
    shapes.append(
        _text_shape(
            seq,
            "CalloutText",
            text_x,
            y,
            max(400_000, (x + w) - text_x),
            h,
            [_para(line, sz=1150, color=theme.text, bold_color=theme.title, ln_spc_pct=115_000, font=theme.body_font)],
            l_ins=90_000,
            r_ins=140_000,
            t_ins=60_000,
            b_ins=60_000,
            anchor="ctr",
        )
    )
    return shapes


def _render_vector_fallback_chart(
    seq: _ShapeSeq,
    chart: dict[str, Any],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
) -> list[str]:
    """Pure DrawingML horizontal bar chart fallback when matplotlib is unavailable."""
    labels = [str(v) for v in (chart.get("labels") or [])][:8]
    raw_s = list(chart.get("series") or [])
    vals = [_chart_number(v) for v in (raw_s[0].get("values") or [])[: len(labels)]] if raw_s else []
    given = [v for v in vals if v is not None]
    if not labels or not given:
        return []
    prefix = str(chart.get("value_prefix") or "")
    suffix = str(chart.get("value_suffix") or "")
    lo, hi = min(0.0, *given), max(0.0, *given)
    span = (hi - lo) or 1.0
    shapes = [_rect_shape(seq, "ChartCard", x, y, w, h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=3500)]
    cur_y = y + 140_000
    ctitle = str(chart.get("title") or "").strip()
    if ctitle:
        shapes.append(_text_shape(seq, "ChartTitle", x + 160_000, cur_y, w - 320_000, 300_000, [_para(ctitle, sz=1300, color=theme.title, bold=True, parse_bold=False, font=theme.heading_font)]))
        cur_y += 340_000
    row_h = max(280_000, min(480_000, (y + h - 140_000 - cur_y) // len(labels)))
    lbl_w = int(w * 0.28)
    bar_max_w = int(w * 0.52)
    for i, (lbl, v) in enumerate(zip(labels, vals)):
        ry = cur_y + i * row_h
        shapes.append(_text_shape(seq, f"BarLbl_{i}", x + 140_000, ry, lbl_w, row_h, [_para(lbl[:24], sz=1050, color=theme.text, align="r", parse_bold=False, font=theme.body_font)], anchor="ctr"))
        if v is None:
            continue
        bw = max(60_000, int(bar_max_w * (abs(v) / span)))
        zero = x + 180_000 + lbl_w + int(bar_max_w * (-lo / span))
        left = max(x + 180_000 + lbl_w, zero - bw) if v < 0 else zero
        shapes.append(_rect_shape(seq, f"Bar_{i}", left, ry + int(row_h * 0.2), bw, int(row_h * 0.6), fill=theme.chart_palette[i % len(theme.chart_palette)], rounded=True, radius_adj=12000))
        shapes.append(_text_shape(seq, f"BarVal_{i}", max(zero, left + bw) + 40_000, ry, 950_000, row_h, [_para(_fmt_val(v, prefix, suffix), sz=1050, color=theme.title, bold=True, parse_bold=False, font=theme.heading_font)], anchor="ctr"))
    return shapes


def _render_slide_body_components(
    seq: _ShapeSeq,
    sec: dict[str, Any],
    *,
    box_x: int,
    box_y: int,
    box_w: int,
    box_h: int,
    theme: DeckTheme,
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    extra_rels: list[tuple[str, str]],
    slide_image: SlideImageAsset | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    pack_icon_ctx: PackIconContext | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    """Render KPI strips, charts, tables, images, column cards, icon grids, process timelines, and callouts
    strictly inside `(box_x, box_y, box_w, box_h)`."""
    shapes: list[str] = []
    cur_y = box_y
    end_y = box_y + box_h
    callout_h = 0
    if sec["callout"]:
        callout_h = min(660_000, max(460_000, int(box_h * 0.14)))
        end_y -= callout_h + 140_000

    metrics = sec["metrics"]
    columns = sec["columns"]
    icon_items = sec["icon_items"]
    steps = sec["steps"]
    table = sec["table"]
    chart = sec["chart"]
    bullets = sec["bullets"]
    text = sec["text"]

    has_main_body = bool(columns or icon_items or steps or table or chart or slide_image or bullets or text)
    ic_kw = {
        "pack_icon_ctx": pack_icon_ctx,
        "extra_rels": extra_rels,
        "media_out": media_out,
        "media_counter": media_counter,
        "warnings": warnings,
    }

    # 1. KPI strip (or full KPI showcase if no other body)
    if metrics:
        if not has_main_body and len(metrics) > 4:
            half = (len(metrics) + 1) // 2
            row_h = max(700_000, (end_y - cur_y - 200_000) // 2)
            shapes.extend(_render_kpi_strip(seq, metrics[:half], box_x, cur_y, box_w, row_h, theme, **ic_kw))
            shapes.extend(_render_kpi_strip(seq, metrics[half:], box_x, cur_y + row_h + 200_000, box_w, row_h, theme, **ic_kw))
            cur_y = end_y
        elif not has_main_body:
            kpi_h = min(2_150_000, max(900_000, end_y - cur_y))
            top_pad = max(0, ((end_y - cur_y) - kpi_h) // 2)
            shapes.extend(_render_kpi_strip(seq, metrics, box_x, cur_y + top_pad, box_w, kpi_h, theme, **ic_kw))
            cur_y = end_y
        else:
            kpi_h = min(1_260_000, max(820_000, int((end_y - cur_y) * 0.27)))
            shapes.extend(_render_kpi_strip(seq, metrics, box_x, cur_y, box_w, kpi_h, theme, **ic_kw))
            cur_y += kpi_h + 180_000

    avail_h = max(800_000, end_y - cur_y)

    # 2. Main body layout
    if slide_image is not None and not chart:
        has_side = bool(bullets or text or table)
        pos = (slide_image.position or "right").strip().lower()
        cap_h = 240_000 if slide_image.caption else 0
        if has_side and pos in ("right", "left"):
            img_w = int(box_w * 0.48)
            gap = 220_000
            txt_w = box_w - img_w - gap
            img_x = (box_x + txt_w + gap) if pos == "right" else box_x
            txt_x = box_x if pos == "right" else (box_x + img_w + gap)
            img_y, img_h = cur_y, avail_h - cap_h
            txt_y, txt_h = cur_y, avail_h
        elif has_side and pos == "top":
            img_w, img_x = box_w, box_x
            img_h = int(avail_h * 0.56) - cap_h
            img_y = cur_y
            txt_x, txt_w = box_x, box_w
            txt_y = cur_y + img_h + cap_h + 140_000
            txt_h = max(500_000, (cur_y + avail_h) - txt_y)
        else:
            img_x, img_y, img_w, img_h = box_x, cur_y, box_w, avail_h - cap_h
            txt_x = txt_y = txt_w = txt_h = 0

        media_counter[0] += 1
        m_ext = "jpg" if slide_image.ext == "jpeg" else "png"
        m_name = f"slide_img{media_counter[0]}.{m_ext}"
        media_out.append((f"ppt/media/{m_name}", slide_image.data))
        rid = _next_extra_rid(extra_rels)
        extra_rels.append((rid, f"../media/{m_name}"))
        shapes.append(_rect_shape(seq, "ImageFrame", img_x, img_y, img_w, img_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=2500))
        px, py, pw, ph, srect = fit_image_box(
            slide_image.width_px,
            slide_image.height_px,
            img_x + 40_000,
            img_y + 40_000,
            max(100_000, img_w - 80_000),
            max(100_000, img_h - 80_000),
            fit=slide_image.fit,
        )
        shapes.append(_pic_shape(seq, "SlideImage", rid, px, py, pw, ph, src_rect=srect))
        if slide_image.caption:
            shapes.append(
                _text_shape(
                    seq,
                    "ImageCaption",
                    img_x,
                    img_y + img_h + 30_000,
                    img_w,
                    cap_h - 30_000,
                    [_para(slide_image.caption, sz=900, color=theme.muted, align="ctr", parse_bold=False, font=theme.body_font)],
                )
            )
        if has_side and txt_w > 0:
            if table:
                shapes.append(_table_shape(seq, "ImgSideTable", txt_x, txt_y, txt_w, txt_h, table, theme))
            else:
                fit_sz = _estimate_fit_font_sz(([text] if text else []) + bullets, txt_w - 300_000, txt_h - 240_000, base_sz=1200, min_sz=950)
                side_paras: list[str] = []
                if text:
                    side_paras.append(_para(text, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=750, ln_spc_pct=122_000, font=theme.body_font))
                for b in bullets:
                    side_paras.append(_para(b, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=650, ln_spc_pct=118_000, bullet_color=theme.accent, bullet_scheme="accent1", font=theme.body_font, theme=theme))
                shapes.append(_rect_shape(seq, "ImgSideCard", txt_x, txt_y, txt_w, txt_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4000))
                shapes.append(_text_shape(seq, "ImgSideBody", txt_x, txt_y, txt_w, txt_h, side_paras, l_ins=170_000, r_ins=160_000, t_ins=150_000, b_ins=130_000))
    elif chart:
        has_side_text = bool(bullets or text or table)
        if has_side_text:
            chart_w = int(box_w * 0.58)
            gap = 220_000
            side_x = box_x + chart_w + gap
            side_w = box_w - chart_w - gap
        else:
            chart_w = box_w
            side_x, side_w = 0, 0

        png_bytes = _render_chart_png(chart, chart_w, avail_h, theme, custom_fonts=custom_fonts)
        if png_bytes:
            media_counter[0] += 1
            media_name = f"chart{media_counter[0]}.png"
            media_out.append((f"ppt/media/{media_name}", png_bytes))
            rid = _next_extra_rid(extra_rels)
            extra_rels.append((rid, f"../media/{media_name}"))
            shapes.append(_rect_shape(seq, "ChartFrame", box_x, cur_y, chart_w, avail_h, fill=theme.bg, border=theme.border, rounded=True, radius_adj=3000))
            shapes.append(_pic_shape(seq, "ChartImg", rid, box_x + 60_000, cur_y + 60_000, chart_w - 120_000, avail_h - 120_000))
        else:
            shapes.extend(_render_vector_fallback_chart(seq, chart, box_x, cur_y, chart_w, avail_h, theme))

        if has_side_text:
            if table:
                shapes.append(_table_shape(seq, "SideTable", side_x, cur_y, side_w, avail_h, table, theme))
            else:
                fit_sz = _estimate_fit_font_sz(([text] if text else []) + bullets, side_w - 310_000, avail_h - 520_000, base_sz=1150, min_sz=900)
                side_paras = [_para("Key Takeaways", sz=1350, color=theme.title, bold=True, spc_aft=800, parse_bold=False, font=theme.heading_font)]
                if text:
                    side_paras.append(_para(text, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=700, ln_spc_pct=122_000, font=theme.body_font))
                for b in bullets:
                    side_paras.append(_para(b, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=600, ln_spc_pct=118_000, bullet_color=theme.accent, bullet_scheme="accent1", font=theme.body_font, theme=theme))
                shapes.append(_rect_shape(seq, "SideCard", side_x, cur_y, side_w, avail_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4000))
                shapes.append(_rect_shape(seq, "SideBar", side_x + 95_000, cur_y, side_w - 190_000, 46_000, fill=theme.accent, fill_scheme="accent1", theme=theme))
                shapes.append(_text_shape(seq, "SideBody", side_x, cur_y + 46_000, side_w, avail_h - 46_000, side_paras, l_ins=160_000, r_ins=150_000, t_ins=140_000, b_ins=120_000))
    elif steps:
        shapes.extend(_render_process_steps(seq, steps, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif icon_items:
        shapes.extend(_render_icon_grid(seq, icon_items, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif table:
        if bullets or text:
            tbl_w = int(box_w * 0.62)
            gap = 220_000
            side_x = box_x + tbl_w + gap
            side_w = box_w - tbl_w - gap
            shapes.append(_table_shape(seq, "DataTable", box_x, cur_y, tbl_w, avail_h, table, theme))
            fit_sz = _estimate_fit_font_sz(([text] if text else []) + bullets, side_w - 310_000, avail_h - 520_000, base_sz=1150, min_sz=900)
            side_paras = [_para("Highlights", sz=1350, color=theme.title, bold=True, spc_aft=800, parse_bold=False, font=theme.heading_font)]
            if text:
                side_paras.append(_para(text, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=700, font=theme.body_font))
            for b in bullets:
                side_paras.append(_para(b, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=600, bullet_color=theme.accent, bullet_scheme="accent1", font=theme.body_font, theme=theme))
            shapes.append(_rect_shape(seq, "TblSideCard", side_x, cur_y, side_w, avail_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4000))
            shapes.append(_rect_shape(seq, "TblSideBar", side_x + 95_000, cur_y, side_w - 190_000, 46_000, fill=theme.accent, fill_scheme="accent1", theme=theme))
            shapes.append(_text_shape(seq, "TblSideText", side_x, cur_y + 46_000, side_w, avail_h - 46_000, side_paras, l_ins=160_000, r_ins=150_000, t_ins=140_000, b_ins=120_000))
        else:
            fn = str(table.get("footnote") or "").strip()
            t_h = avail_h - (280_000 if fn else 0)
            shapes.append(_table_shape(seq, "DataTable", box_x, cur_y, box_w, t_h, table, theme))
            if fn:
                shapes.append(_text_shape(seq, "TableFootnote", box_x, cur_y + t_h + 40_000, box_w, 240_000, [_para(fn, sz=900, color=theme.muted, parse_bold=False, font=theme.body_font)]))
    elif columns:
        shapes.extend(_render_column_cards(seq, columns, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif len(bullets) >= 6 and not text:
        mid = (len(bullets) + 1) // 2
        auto_cols = [
            {"heading": "Key Points", "bullets": bullets[:mid]},
            {"heading": "Additional Detail", "bullets": bullets[mid:]},
        ]
        shapes.extend(_render_column_cards(seq, auto_cols, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif bullets or text:
        fit_sz = _estimate_fit_font_sz(([text] if text else []) + bullets, box_w - 480_000, avail_h - 380_000, base_sz=1400 if len(bullets) <= 4 else 1300, min_sz=950)
        paras = []
        if text:
            paras.append(_para(text, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=1000, ln_spc_pct=128_000, font=theme.body_font))
        for b in bullets:
            paras.append(_para(b, sz=fit_sz, color=theme.text, bold_color=theme.title, spc_aft=800, ln_spc_pct=122_000, bullet_color=theme.accent, bullet_scheme="accent1", font=theme.body_font, theme=theme))
        shapes.append(_rect_shape(seq, "ContentCard", box_x, cur_y, box_w, avail_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=3200))
        shapes.append(_text_shape(seq, "ContentBody", box_x, cur_y, box_w, avail_h, paras, l_ins=240_000, r_ins=240_000, t_ins=200_000, b_ins=180_000, anchor="t"))

    if sec["callout"] and callout_h > 0:
        shapes.extend(_render_callout(seq, sec["callout"], box_x, end_y + 140_000, box_w, callout_h, theme, **ic_kw))
    return shapes


def build_cover_slide(
    *,
    title: str,
    subtitle: str,
    date_label: str,
    watermark: str,
    theme: DeckTheme,
    kicker: str = "EXECUTIVE PRESENTATION",
    logo: BrandLogoAsset | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    seq = _ShapeSeq()
    sw, sh = theme.slide_w, theme.slide_h
    mx = max(457_200, int(sw * 0.052))
    right_w = int(sw * 0.28)
    right_x = sw - right_w
    left_w = max(3_500_000, right_x - mx - 300_000)
    extra_rels: list[tuple[str, str]] = []
    title_clr = "FFFFFF" if contrast_ratio("FFFFFF", theme.cover_bg) >= contrast_ratio("0F172A", theme.cover_bg) else "0F172A"
    kicker_clr = ensure_contrast(theme.accent, theme.cover_bg, 3.0)

    shapes: list[str] = [
        _rect_shape(seq, "CoverPanel", right_x, 0, right_w, sh, fill=theme.cover_panel),
        _rect_shape(seq, "CoverAccentStripe", right_x, 0, 72_000, sh, fill=theme.accent, fill_scheme="accent1", theme=theme),
        _rect_shape(seq, "CoverAccentCorner", sw - 1_200_000, sh - 1_200_000, 1_200_000, 1_200_000, fill=theme.accent, fill_scheme="accent1", theme=theme),
        _rect_shape(seq, "CoverAccentMask", sw - 1_120_000, sh - 1_120_000, 1_200_000, 1_200_000, fill=theme.cover_panel),
    ]
    logo_xml, _ = _place_logo(
        seq, logo, extra_rels, slide_w=sw, slide_h=sh, position=theme.logo_position, width_in=theme.logo_width_in, is_cover=True
    )
    if logo_xml:
        shapes.append(logo_xml)

    kicker_txt = (theme.brand_name or kicker).upper()
    shapes.extend(
        [
            _text_shape(
                seq,
                "CoverKicker",
                mx + 120_000,
                int(sh * 0.19),
                left_w,
                300_000,
                [_para(kicker_txt, sz=1050, color=kicker_clr, bold=True, parse_bold=False, font=theme.heading_font)],
            ),
            _text_shape(
                seq,
                "CoverTitle",
                mx + 120_000,
                int(sh * 0.25),
                left_w,
                int(sh * 0.28),
                [_para(title, sz=3800 if len(title) <= 44 else 3200, color=title_clr, bold=True, ln_spc_pct=112_000, parse_bold=False, font=theme.heading_font)],
                anchor="t",
            ),
            _rect_shape(seq, "CoverRule", mx + 120_000, int(sh * 0.55), 1_100_000, 48_000, fill=theme.accent, fill_scheme="accent1", theme=theme),
            _text_shape(
                seq,
                "CoverSubtitle",
                mx + 120_000,
                int(sh * 0.58),
                left_w,
                int(sh * 0.16),
                [_para(subtitle or "Investment Committee Briefing", sz=1600, color=theme.cover_sub, ln_spc_pct=128_000, parse_bold=False, font=theme.body_font)],
            ),
            _text_shape(
                seq,
                "CoverMeta",
                mx + 120_000,
                int(sh * 0.84),
                left_w,
                600_000,
                [
                    _para(date_label, sz=1100, color=theme.cover_sub, bold=True, spc_aft=250, parse_bold=False, font=theme.heading_font),
                    _para(theme.footer_text or watermark, sz=850, color=theme.cover_meta, parse_bold=False, font=theme.body_font),
                ],
            ),
        ]
    )
    return _slide_shell(shapes, bg_hex=theme.cover_bg), extra_rels


def build_section_divider_slide(
    *,
    section_num: int,
    heading: str,
    subtitle: str,
    watermark: str,
    theme: DeckTheme,
    logo: BrandLogoAsset | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    seq = _ShapeSeq()
    sw, sh = theme.slide_w, theme.slide_h
    mx = max(457_200, int(sw * 0.052))
    extra_rels: list[tuple[str, str]] = []
    title_clr = "FFFFFF" if contrast_ratio("FFFFFF", theme.cover_bg) >= contrast_ratio("0F172A", theme.cover_bg) else "0F172A"
    num_clr = ensure_contrast(theme.accent, theme.cover_bg, 3.0)

    shapes = [
        _rect_shape(seq, "SecLeftStripe", 0, 0, 140_000, sh, fill=theme.accent, fill_scheme="accent1", theme=theme),
        _text_shape(
            seq,
            "SecNum",
            mx + 200_000,
            int(sh * 0.27),
            2_000_000,
            700_000,
            [_para(f"{section_num:02d}", sz=4400, color=num_clr, bold=True, parse_bold=False, font=theme.heading_font)],
        ),
        _text_shape(
            seq,
            "SecTitle",
            mx + 200_000,
            int(sh * 0.39),
            sw - mx - 600_000,
            int(sh * 0.19),
            [_para(heading, sz=3400, color=title_clr, bold=True, ln_spc_pct=112_000, parse_bold=False, font=theme.heading_font)],
        ),
        _rect_shape(seq, "SecRule", mx + 200_000, int(sh * 0.59), 1_100_000, 44_000, fill=theme.accent, fill_scheme="accent1", theme=theme),
    ]
    logo_xml, _ = _place_logo(
        seq, logo, extra_rels, slide_w=sw, slide_h=sh, position=theme.logo_position, width_in=theme.logo_width_in, is_cover=True
    )
    if logo_xml:
        shapes.append(logo_xml)
    if subtitle:
        shapes.append(
            _text_shape(
                seq,
                "SecSub",
                mx + 200_000,
                int(sh * 0.62),
                sw - mx - 800_000,
                900_000,
                [_para(subtitle, sz=1500, color=theme.cover_sub, ln_spc_pct=125_000, parse_bold=False, font=theme.body_font)],
            )
        )
    footer_lbl = theme.footer_text or watermark
    if footer_lbl:
        shapes.append(
            _text_shape(
                seq,
                "SecFooter",
                mx + 200_000,
                int(sh * 0.90),
                sw - mx - 800_000,
                320_000,
                [_para(footer_lbl, sz=850, color=theme.cover_meta, parse_bold=False, font=theme.body_font)],
            )
        )
    return _slide_shell(shapes, bg_hex=theme.cover_bg), extra_rels


def build_modern_content_slide(
    *,
    section: dict[str, Any],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    logo: BrandLogoAsset | None = None,
    slide_image: SlideImageAsset | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    pack_icon_ctx: PackIconContext | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build one standalone content slide, returning `(slide_xml, [(rel_id, media_rel_target), ...])`."""
    sec = _normalize_section(section)
    seq = _ShapeSeq()
    extra_rels: list[tuple[str, str]] = []
    sw, sh = theme.slide_w, theme.slide_h
    mx = max(457_200, int(sw * 0.052))
    cw = sw - 2 * mx
    hdr_rule_y = int(sh * 0.169)
    body_top = int(sh * 0.190)
    body_bot = int(sh * 0.913)
    ftr_rule_y = int(sh * 0.927)
    ftr_text_y = int(sh * 0.935)

    shapes: list[str] = [
        _rect_shape(seq, "TopAccent", 0, 0, sw, 54_000, fill=theme.accent, fill_scheme="accent1", theme=theme),
    ]

    logo_xml, reserved_right = _place_logo(
        seq, logo, extra_rels, slide_w=sw, slide_h=sh, position=theme.logo_position, width_in=theme.logo_width_in, is_cover=False
    )
    if logo_xml:
        shapes.append(logo_xml)
    hdr_w = max(2_500_000, cw - reserved_right)

    has_kicker = bool(sec["kicker"])
    has_sub = bool(sec["subtitle"])
    if has_kicker:
        shapes.append(
            _text_shape(
                seq,
                "Kicker",
                mx,
                int(sh * 0.024),
                hdr_w,
                210_000,
                [_para(sec["kicker"].upper(), sz=950, color=theme.accent, bold=True, parse_bold=False, font=theme.heading_font, scheme_slot="accent1", theme=theme)],
            )
        )
    title_y = int(sh * 0.052) if has_kicker else int(sh * 0.034)
    title_h = int(sh * 0.064) if has_sub else int(sh * 0.085)
    title_sz = 2300 if len(sec["heading"]) <= 58 else 2000
    shapes.append(
        _text_shape(
            seq,
            "SlideTitle",
            mx,
            title_y,
            hdr_w,
            title_h,
            [_para(sec["heading"], sz=title_sz, color=theme.title, bold=True, parse_bold=False, font=theme.heading_font)],
            anchor="ctr" if not has_sub else "t",
        )
    )
    if has_sub:
        shapes.append(
            _text_shape(
                seq,
                "SlideSubtitle",
                mx,
                int(sh * 0.116),
                hdr_w,
                310_000,
                [_para(sec["subtitle"], sz=1200, color=theme.muted, parse_bold=False, font=theme.body_font)],
                anchor="t",
            )
        )
    shapes.append(_rect_shape(seq, "HeaderRule", mx, hdr_rule_y, cw, 12_700, fill=theme.border))

    shapes.extend(
        _render_slide_body_components(
            seq,
            sec,
            box_x=mx,
            box_y=body_top,
            box_w=cw,
            box_h=max(1_000_000, body_bot - body_top),
            theme=theme,
            media_out=media_out,
            media_counter=media_counter,
            extra_rels=extra_rels,
            slide_image=slide_image,
            custom_fonts=custom_fonts,
            pack_icon_ctx=pack_icon_ctx,
            warnings=warnings,
        )
    )

    shapes.append(_rect_shape(seq, "FooterRule", mx, ftr_rule_y, cw, 9_525, fill=theme.border))
    if theme.footer_text:
        left_footer = theme.footer_text
    else:
        left_footer = f"{deck_title}  ·  {watermark}" if watermark else deck_title
    shapes.append(
        _text_shape(
            seq,
            "FooterLeft",
            mx,
            ftr_text_y,
            cw - 1_500_000,
            260_000,
            [_para(left_footer[:130], sz=850, color=theme.footer, parse_bold=False, font=theme.body_font)],
            anchor="ctr",
        )
    )
    if total_slides > 0:
        shapes.append(
            _text_shape(
                seq,
                "FooterPage",
                sw - mx - 1_400_000,
                ftr_text_y,
                1_400_000,
                260_000,
                [_para(f"{slide_num} / {total_slides}", sz=850, color=theme.muted, bold=True, align="r", parse_bold=False, font=theme.heading_font)],
                anchor="ctr",
            )
        )

    bg_override = sec["override_bg"] or theme.bg
    return _slide_shell(shapes, bg_hex=bg_override), extra_rels


# ==============================================================================
# CORPORATE TEMPLATE-NATIVE SLIDE BUILDERS (SLIDE LAYOUT & PLACEHOLDER BINDING)
# ==============================================================================


def build_template_cover_slide(
    *,
    layout: LayoutSpec,
    title: str,
    subtitle: str,
    date_label: str,
    watermark: str,
    theme: DeckTheme,
    kicker: str = "EXECUTIVE PRESENTATION",
    logo: BrandLogoAsset | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build a cover slide bound natively to the corporate template's Cover / Title Slide layout."""
    title_ph = layout.find_placeholder("ctrTitle", "title")
    sub_ph = layout.find_placeholder("subTitle", "body", "obj")
    dt_ph = layout.find_placeholder("dt")
    ftr_ph = layout.find_placeholder("ftr")
    sld_num_ph = layout.find_placeholder("sldNum")

    if title_ph is None and sub_ph is None:
        return build_cover_slide(
            title=title, subtitle=subtitle, date_label=date_label, watermark=watermark, theme=theme, kicker=kicker, logo=logo
        )

    seq = _ShapeSeq()
    extra_rels: list[tuple[str, str]] = []
    shapes: list[str] = []
    if title_ph is not None:
        shapes.append(_placeholder_shape(seq, title_ph, [_inherited_para(title)]))
    if sub_ph is not None:
        sub_lines = [subtitle or kicker]
        if date_label and dt_ph is None:
            sub_lines.append(date_label)
        shapes.append(_placeholder_shape(seq, sub_ph, [_inherited_para(ln) for ln in sub_lines if ln]))
    if dt_ph is not None and date_label:
        shapes.append(_placeholder_shape(seq, dt_ph, [_inherited_para(date_label)]))
    footer_lbl = theme.footer_text or watermark
    if ftr_ph is not None and footer_lbl:
        shapes.append(_placeholder_shape(seq, ftr_ph, [_inherited_para(footer_lbl)]))
    if logo is not None:
        avoid = tuple(
            list(layout.master_pic_boxes)
            + [(p.x, p.y, p.cx, p.cy) for p in (title_ph, sub_ph, dt_ph, ftr_ph, sld_num_ph) if p and p.cx > 0 and p.cy > 0]
        )
        logo_xml, _ = _place_logo(
            seq,
            logo,
            extra_rels,
            slide_w=theme.slide_w,
            slide_h=theme.slide_h,
            position=theme.logo_position,
            width_in=theme.logo_width_in,
            is_cover=True,
            avoid_boxes=avoid,
            warnings=warnings,
            slide_label="cover slide",
        )
        if logo_xml:
            shapes.append(logo_xml)
    return _slide_shell(shapes, bg_hex=None), extra_rels


def build_template_divider_slide(
    *,
    layout: LayoutSpec,
    section_num: int,
    heading: str,
    subtitle: str,
    watermark: str,
    theme: DeckTheme,
    logo: BrandLogoAsset | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build a section divider slide bound natively to the corporate template's Section Header layout."""
    title_ph = layout.find_placeholder("title", "ctrTitle")
    sub_ph = layout.find_placeholder("subTitle", "body", "obj")
    ftr_ph = layout.find_placeholder("ftr")
    dt_ph = layout.find_placeholder("dt")
    sld_num_ph = layout.find_placeholder("sldNum")
    if title_ph is None:
        return build_section_divider_slide(
            section_num=section_num, heading=heading, subtitle=subtitle, watermark=watermark, theme=theme, logo=logo
        )
    seq = _ShapeSeq()
    extra_rels: list[tuple[str, str]] = []
    shapes: list[str] = [_placeholder_shape(seq, title_ph, [_inherited_para(f"{section_num:02d}  {heading}")])]
    if sub_ph is not None and subtitle:
        shapes.append(_placeholder_shape(seq, sub_ph, [_inherited_para(subtitle)]))
    footer_lbl = theme.footer_text or watermark
    if ftr_ph is not None and footer_lbl:
        shapes.append(_placeholder_shape(seq, ftr_ph, [_inherited_para(footer_lbl)]))
    if logo is not None:
        avoid = tuple(
            list(layout.master_pic_boxes)
            + [(p.x, p.y, p.cx, p.cy) for p in (title_ph, sub_ph, ftr_ph, dt_ph, sld_num_ph) if p and p.cx > 0 and p.cy > 0]
        )
        logo_xml, _ = _place_logo(
            seq,
            logo,
            extra_rels,
            slide_w=theme.slide_w,
            slide_h=theme.slide_h,
            position=theme.logo_position,
            width_in=theme.logo_width_in,
            is_cover=True,
            avoid_boxes=avoid,
            warnings=warnings,
            slide_label=f"section {section_num}",
        )
        if logo_xml:
            shapes.append(logo_xml)
    return _slide_shell(shapes, bg_hex=None), extra_rels


def _effective_layout_theme(layout: LayoutSpec, theme: DeckTheme) -> DeckTheme:
    """Resolve effective slide theme from `layout`'s own slide master, `clrMapOvr`, and background (M5)."""
    lay_bg = layout.bg_hex or layout.resolve_scheme_hex("bg1")
    lay_tx1 = layout.resolve_scheme_hex("tx1")
    lay_tx2 = layout.resolve_scheme_hex("tx2")
    lay_bg2 = layout.resolve_scheme_hex("bg2")
    lay_acc = layout.clr_scheme.get("accent1") if layout.clr_scheme else None
    lay_accents = tuple(
        layout.clr_scheme[k]
        for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
        if k in layout.clr_scheme
    )
    needs_lay_theme = (
        (lay_bg is not None and lay_bg != theme.bg)
        or (lay_acc is not None and lay_acc != theme.accent and theme.use_scheme_clr)
        or (layout.major_font and layout.major_font != theme.heading_font and theme.use_scheme_clr)
    )
    if not needs_lay_theme:
        return theme

    eff_bg_use = lay_bg or theme.bg
    eff_dark_use = is_dark_color(eff_bg_use)
    eff_pri = (
        (lay_tx2 or lay_tx1 or theme.table_hdr_bg)
        if not eff_dark_use
        else (lay_acc or theme.accent)
    )
    ov_lay: dict[str, Any] = {
        "brand_name": theme.brand_name,
        "footer_text": theme.footer_text,
        "logo_position": theme.logo_position,
        "logo_width_in": theme.logo_width_in,
    }
    if lay_tx1 and contrast_ratio(lay_tx1, eff_bg_use) >= 4.5:
        ov_lay["title"] = lay_tx1
        ov_lay["text"] = lay_tx2 if (eff_dark_use and lay_tx2 and contrast_ratio(lay_tx2, eff_bg_use) >= 4.5) else lay_tx1
    if lay_bg2 and lay_bg2 != eff_bg_use and is_dark_color(lay_bg2) == eff_dark_use:
        ov_lay["surface"] = lay_bg2
    return _synthesize_theme_from_colors(
        name=theme.name,
        primary=eff_pri,
        accent=(lay_acc if (lay_acc and theme.use_scheme_clr) else theme.accent),
        bg=eff_bg_use,
        heading_font=(layout.major_font if (layout.major_font and theme.use_scheme_clr) else theme.heading_font),
        body_font=(layout.minor_font if (layout.minor_font and theme.use_scheme_clr) else theme.body_font),
        mono_font=theme.mono_font,
        chart_palette=(lay_accents if (lay_accents and theme.use_scheme_clr) else theme.chart_palette),
        overrides=ov_lay,
        use_scheme_clr=theme.use_scheme_clr,
        slide_w=theme.slide_w,
        slide_h=theme.slide_h,
    )


def build_template_content_slide(
    *,
    layout: LayoutSpec,
    section: dict[str, Any],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    logo: BrandLogoAsset | None = None,
    slide_image: SlideImageAsset | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    styling_mode: str = "theme_master",
    warnings: list[str] | None = None,
    pack_icon_ctx: PackIconContext | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """Build a content slide inheriting the corporate Slide Layout's master chrome, placeholders, and safe content box."""
    sec = _normalize_section(section)
    seq = _ShapeSeq()
    extra_rels: list[tuple[str, str]] = []
    shapes: list[str] = []

    title_ph = layout.find_placeholder("title", "ctrTitle")
    col_pairs = layout.column_placeholder_pairs()
    body_phs = [b for _, b in col_pairs]
    ftr_ph = layout.find_placeholder("ftr")
    sld_num_ph = layout.find_placeholder("sldNum")

    # M5: Resolve layout's own master background, clrMapOvr, theme palette, and fonts
    # (Skip for shape-styled decks like Canva exports where the master is a blank white shell)
    eff_theme = theme if styling_mode == "slide_shapes" else _effective_layout_theme(layout, theme)

    # 1. Populate native title placeholder (or draw a clean header if using a Blank layout)
    heading_text = f"{sec['kicker'].upper()} — {sec['heading']}" if sec["kicker"] else sec["heading"]
    synth_title_box: tuple[int, int, int, int] | None = None
    if title_ph is not None:
        shapes.append(_placeholder_shape(seq, title_ph, [_inherited_para(heading_text)]))
    else:
        mx = max(457_200, int(theme.slide_w * 0.052))
        synth_title_box = (mx, int(theme.slide_h * 0.04), theme.slide_w - 2 * mx, int(theme.slide_h * 0.09))
        shapes.append(
            _text_shape(
                seq,
                "SlideTitle",
                synth_title_box[0],
                synth_title_box[1],
                synth_title_box[2],
                synth_title_box[3],
                [_para(heading_text, sz=2200, color=eff_theme.title, bold=True, parse_bold=False, font=eff_theme.heading_font)],
            )
        )

    # Optional explicit logo overlay — avoid populated placeholders (title, content, ftr, sldNum) & master logos (M8, N5)
    # Content slides do not emit the date (`dt`) placeholder, keeping bottom_left available on standard Office layouts.
    if logo is not None:
        avoid_list: list[tuple[int, int, int, int]] = list(layout.master_pic_boxes)
        for ph_avoid in (title_ph, ftr_ph, sld_num_ph):
            if ph_avoid is not None and ph_avoid.cx > 0 and ph_avoid.cy > 0:
                avoid_list.append((ph_avoid.x, ph_avoid.y, ph_avoid.cx, ph_avoid.cy))
        if title_ph is None and synth_title_box is not None:
            avoid_list.append(synth_title_box)
        if layout.content_box[2] > 0 and layout.content_box[3] > 0:
            avoid_list.append(layout.content_box)
        logo_xml, _ = _place_logo(
            seq,
            logo,
            extra_rels,
            slide_w=theme.slide_w,
            slide_h=theme.slide_h,
            position=theme.logo_position,
            width_in=theme.logo_width_in,
            is_cover=False,
            avoid_boxes=tuple(avoid_list),
            warnings=warnings,
            slide_label=f"slide {slide_num}",
        )
        if logo_xml:
            shapes.append(logo_xml)

    # 2. Check if this slide maps 100% cleanly onto native layout placeholders (pure bullets/text or pure 2-column)
    has_rich = bool(
        sec["metrics"] or sec["chart"] or sec["table"] or sec["icon_items"] or sec["steps"] or sec["callout"] or slide_image
    )
    has_col_icons = any(isinstance(c, dict) and c.get("icon") for c in sec["columns"])
    pure_bullets_or_text = (not has_rich) and (not sec["columns"]) and bool(sec["bullets"] or sec["text"])
    pure_two_col = (not has_rich) and len(sec["columns"]) == 2 and (not has_col_icons) and len(col_pairs) >= 2

    if pure_bullets_or_text and len(body_phs) >= 1 and not sec["subtitle"]:
        paras: list[str] = []
        if sec["text"]:
            paras.append(_inherited_para(sec["text"], bold_lead=True))
        for b in sec["bullets"]:
            paras.append(_inherited_para(b, bold_lead=True))
        shapes.append(_placeholder_shape(seq, body_phs[0], paras))
    elif pure_two_col and not sec["subtitle"]:
        # M8: Pair each column left-to-right; on Comparison layouts populate separate header & body placeholders
        for ci in range(2):
            col = sec["columns"][ci]
            hdr_ph, bdy_ph = col_pairs[ci]
            chdr = str(col.get("heading") or col.get("title") or "").strip()
            ctxt = str(col.get("text") or col.get("body") or "").strip()
            c_paras: list[str] = []
            if hdr_ph is not None:
                if chdr:
                    shapes.append(_placeholder_shape(seq, hdr_ph, [_inherited_para(chdr)]))
                if ctxt:
                    c_paras.append(_inherited_para(ctxt, bold_lead=True))
                for b in col.get("bullets") or col.get("items") or []:
                    bs = str(b).strip()
                    if bs:
                        c_paras.append(_inherited_para(bs, bold_lead=True))
            else:
                if chdr:
                    c_paras.append(_inherited_para(f"**{chdr}**", bold_lead=True))
                if ctxt:
                    c_paras.append(_inherited_para(ctxt, bold_lead=True))
                for b in col.get("bullets") or col.get("items") or []:
                    bs = str(b).strip()
                    if bs:
                        c_paras.append(_inherited_para(bs, bold_lead=True, level=1 if chdr else 0))
            shapes.append(_placeholder_shape(seq, bdy_ph, c_paras))
    else:
        # Render rich components strictly inside the corporate layout's safe content box!
        bx, by, bw, bh = layout.content_box
        if sec["subtitle"]:
            sub_h = min(340_000, int(bh * 0.10))
            shapes.append(
                _text_shape(
                    seq,
                    "SlideSubtitle",
                    bx,
                    by,
                    bw,
                    sub_h,
                    [_para(sec["subtitle"], sz=1150, color=eff_theme.muted, parse_bold=False, font=eff_theme.body_font)],
                )
            )
            by += sub_h + 60_000
            bh = max(800_000, bh - sub_h - 60_000)

        shapes.extend(
            _render_slide_body_components(
                seq,
                sec,
                box_x=bx,
                box_y=by,
                box_w=bw,
                box_h=bh,
                theme=eff_theme,
                media_out=media_out,
                media_counter=media_counter,
                extra_rels=extra_rels,
                slide_image=slide_image,
                custom_fonts=custom_fonts,
                pack_icon_ctx=pack_icon_ctx,
                warnings=warnings,
            )
        )

    # 3. Populate native corporate footer / slide number placeholders (using real PowerPoint slidenum field)
    footer_lbl = theme.footer_text or (f"{deck_title}  ·  {watermark}" if watermark else deck_title)
    if ftr_ph is not None and footer_lbl:
        shapes.append(_placeholder_shape(seq, ftr_ph, [_inherited_para(footer_lbl[:130])]))
    elif footer_lbl and (theme.footer_text or not layout.placeholders):
        mx = max(457_200, int(theme.slide_w * 0.052))
        fy = max(layout.content_box[1] + layout.content_box[3] + 40_000, theme.slide_h - 330_000)
        if fy + 200_000 <= theme.slide_h - 40_000:
            shapes.append(
                _text_shape(
                    seq,
                    "BrandFooter",
                    mx,
                    fy,
                    theme.slide_w - 2 * mx - 1_400_000,
                    200_000,
                    [_para(footer_lbl[:130], sz=850, color=eff_theme.footer, parse_bold=False, font=eff_theme.body_font)],
                    anchor="ctr",
                )
            )
    if sld_num_ph is not None and total_slides > 0:
        fld_para = (
            '<a:p><a:fld id="{B6F15528-F159-4107-2D04-8519D502C07D}" type="slidenum">'
            f'<a:rPr lang="en-US" smtClean="0"/><a:t>{slide_num}</a:t></a:fld></a:p>'
        )
        shapes.append(_placeholder_shape(seq, sld_num_ph, [fld_para]))

    # Apply shape-styled deck background when template paints slides directly (e.g. dark Canva export)
    final_bg = sec["override_bg"]
    if final_bg is None and styling_mode == "slide_shapes" and eff_theme.bg.upper() != (layout.bg_hex or "FFFFFF").upper():
        final_bg = eff_theme.bg
    return _slide_shell(shapes, bg_hex=final_bg), extra_rels


def build_provenance_appendix_slide(
    *,
    space_id: str,
    epoch: int,
    task_id: str,
    root_task_id: str,
    generated_at: str,
    sources: list[str],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    template_layout: LayoutSpec | None = None,
    styling_mode: str = "theme_master",
) -> tuple[str, list[tuple[str, str]]]:
    sec = {
        "kicker": "GOVERNANCE & AUDIT",
        "heading": "Data Provenance & Verification",
        "subtitle": "Generated inside Conclave's isolated compliance sandbox with deterministic verification.",
        "columns": [
            {
                "heading": "Execution Envelope",
                "icon": "shield_check",
                "bullets": [
                    f"**Space ID:** {space_id}",
                    f"**Epoch:** {epoch}",
                    f"**Task ID:** {task_id}",
                    f"**Root Task:** {root_task_id}",
                    f"**Generated (UTC):** {generated_at}",
                ],
            },
            {
                "heading": "Cited Data Sources",
                "icon": "database",
                "bullets": [f"**Source:** {s}" for s in (sources[:10] or ["Sandbox workspace / analytical model"])],
            },
        ],
        "callout": {
            "title": "Compliance Envelope",
            "text": "DLP-scanned, macro-free OOXML package verified round-trip via Extend-HQ extend-slides.",
            "tone": "positive",
            "icon": "check_circle",
        },
    }
    if template_layout is not None:
        return build_template_content_slide(
            layout=template_layout,
            section=sec,
            deck_title=deck_title,
            slide_num=slide_num,
            total_slides=total_slides,
            watermark=watermark,
            theme=theme,
            media_out=[],
            media_counter=[0],
            styling_mode=styling_mode,
        )
    return build_modern_content_slide(
        section=sec,
        deck_title=deck_title,
        slide_num=slide_num,
        total_slides=total_slides,
        watermark=watermark,
        theme=theme,
        media_out=[],
        media_counter=[0],
    )
