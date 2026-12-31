from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from sandbox_mcp.pptx_builder.measures import _XML_CTRL_RE, SLIDE_H, SLIDE_W
from sandbox_mcp.pptx_templates.colors import is_dark_color, normalize_hex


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
        footer="64748B",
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
        footer="5F716C",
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
        footer="64748B",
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
        footer="6B7280",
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
        footer="78716C",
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
