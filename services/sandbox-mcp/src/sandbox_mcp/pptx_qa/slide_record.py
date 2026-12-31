"""What the audit notes down about a slide while it goes through its shapes, and the problems it finds."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from sandbox_mcp.pptx_qa.basics import _STD_SLIDE_H, _STD_SLIDE_W, _norm_txt
from sandbox_mcp.pptx_qa.deck_file import DeckFile, DeckSlide, _Rect
from sandbox_mcp.pptx_qa.geometry import _point_in_rect
from sandbox_mcp.pptx_templates.shape_reading import _extract_bg_hex


class LayoutIssues:
    def __init__(self) -> None:
        self.found: list[dict[str, Any]] = []
        self._seen: set[tuple[Any, ...]] = set()

    def add(self, slide_index: int, severity: str, code: str, shape: str, detail: str) -> None:
        key = (slide_index, code, shape[:48])
        if key in self._seen:
            return
        self._seen.add(key)
        self.found.append(
            {
                "slide_index": slide_index,
                "severity": severity,
                "code": code,
                "shape": shape[:64],
                "detail": detail[:220],
            }
        )


@dataclass(frozen=True)
class AuditedText:
    name: str
    rect: _Rect
    needed_rect: _Rect
    text: str
    is_master: bool = False

    @property
    def compared_text(self) -> str:
        return _norm_txt(self.text)


@dataclass
class SlideRecord:
    index: int
    slide: DeckSlide
    slide_w: int
    slide_h: int
    background: str
    issues: LayoutIssues
    placeholder_bounds: dict[tuple[str, str | None], _Rect]
    filled_areas: list[tuple[_Rect, str]] = field(default_factory=list)
    covering_areas: list[_Rect] = field(default_factory=list)
    pictures: list[_Rect] = field(default_factory=list)
    texts: list[AuditedText] = field(default_factory=list)
    tables: list[tuple[str, _Rect]] = field(default_factory=list)

    @property
    def scale(self) -> float:
        """How much bigger this slide is than a 13.33 x 7.5 inch one."""
        return max(0.75, min(2.0, min(self.slide_w / _STD_SLIDE_W, self.slide_h / _STD_SLIDE_H)))

    def add_issue(self, severity: str, code: str, shape: str, detail: str) -> None:
        self.issues.add(self.index, severity, code, shape, detail)

    def surface_at(self, x: int, y: int) -> str:
        """The color of the topmost filled area at this point, or that of the slide."""
        for area, color in reversed(self.filled_areas):
            if _point_in_rect(x, y, area):
                return color
        return self.background

    def inches_outside(self, rect: _Rect) -> float | None:
        """How far this goes past the edge of the slide, or nothing when it stays inside."""
        x, y, w, h = rect
        allowed = round(55_000 * self.scale)
        right, bottom = (x + w) - self.slide_w, (y + h) - self.slide_h
        if x >= -allowed and y >= -allowed and right <= allowed and bottom <= allowed:
            return None
        return max(0, -x, -y, right, bottom) / 914_400.0


def _start_record(deck: DeckFile, index: int, slide: DeckSlide, issues: LayoutIssues) -> SlideRecord:
    background = (
        _extract_bg_hex(slide.root, slide.clr_scheme, slide.clr_map)
        or (slide.layout.bg_hex if slide.layout else None)
        or deck.catalog.master_bg_hex
        or slide.clr_scheme.get(slide.clr_map.get("bg1", "lt1"))
        or "FFFFFF"
    )
    return SlideRecord(
        index=index,
        slide=slide,
        slide_w=deck.catalog.slide_w,
        slide_h=deck.catalog.slide_h,
        background=background,
        issues=issues,
        placeholder_bounds=slide.placeholder_bounds(),
    )
