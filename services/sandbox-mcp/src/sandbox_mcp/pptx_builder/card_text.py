from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from typing import Any

from sandbox_mcp.pptx_builder.colors import _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.themes import DeckTheme


@dataclass(frozen=True)
class CardText:
    heading: str
    text: str
    bullets: list[str]

    @property
    def lines(self) -> list[str]:
        return _text_lines(self.text, self.bullets)


@dataclass(frozen=True)
class CardTone:
    """The color of a card, and the color of the presentation it stands for, if it is one."""

    color: str
    scheme: str | None

    def icon_color(self, theme: DeckTheme) -> str:
        return f"scheme:{self.scheme}" if self.scheme and theme.use_scheme_clr else self.color


def _text_lines(text: str, bullets: list[str]) -> list[str]:
    return ([text] if text else []) + bullets


def _first_of(item: dict[str, Any], names: Sequence[str]) -> Any:
    """The first of these fields that is filled in: a model does not always use the same name."""
    return next((item[name] for name in names if item.get(name)), None)


def _first_text(item: dict[str, Any], names: Sequence[str], default: str = "") -> str:
    return str(_first_of(item, names) or default).strip()


def _read_bullets(item: dict[str, Any], names: Sequence[str]) -> list[str]:
    bullets = _first_of(item, names)
    return [str(b).strip() for b in bullets if str(b).strip()] if isinstance(bullets, list) else []


def _card_tone(theme: DeckTheme, tone: Any, index: int, *, is_accent: bool) -> CardTone:
    """The tone the author asked for; otherwise the accent color or the next color of the charts."""
    if tone:
        return CardTone(_tone_color(theme, tone), _tone_scheme(theme, tone))
    color = theme.accent if is_accent else theme.chart_palette[index % len(theme.chart_palette)]
    return CardTone(color, _tone_scheme(theme, tone) if index == 0 else None)
