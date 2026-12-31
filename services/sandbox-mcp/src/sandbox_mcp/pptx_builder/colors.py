from __future__ import annotations

from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import normalize_hex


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
    if t in (
        "positive",
        "good",
        "green",
        "up",
        "bullish",
        "ok",
        "success",
        "negative",
        "bad",
        "red",
        "down",
        "bearish",
        "risk",
        "danger",
        "alert",
        "warning",
        "warn",
        "amber",
        "caution",
        "neutral_warn",
    ):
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
