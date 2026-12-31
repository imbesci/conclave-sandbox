"""What every drawing step needs: the canvas, the look of the slide, and where on the canvas things go."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from lxml import etree as LET

from sandbox_mcp.pptx_render.colors import _hex_to_rgba, _resolve_fill
from sandbox_mcp.pptx_render.limits import _MAX_NODES_PER_SLIDE
from sandbox_mcp.pptx_render.sizing import PreviewSize

_Rgba = tuple[int, int, int, int]
_SERIF_FONTS = ("georgia", "times", "serif", "garamond", "cambria")


def _is_serif(typeface: str) -> bool:
    return any(name in typeface.lower() for name in _SERIF_FONTS)


@dataclass(frozen=True)
class SlideLook:
    """The colors, the fonts and the placeholders a slide takes from its layout and master."""

    clr_scheme: dict[str, str]
    clr_map: dict[str, str]
    background: str
    text_color: str
    serif: bool
    placeholder_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]]
    layout_root: LET._Element | None
    master_root: LET._Element | None

    def fill_of(self, element: LET._Element | None) -> _Rgba | None:
        fill = _resolve_fill(element, self.clr_scheme, self.clr_map)
        return _hex_to_rgba(fill[0], fill[1]) if fill else None


@dataclass
class SlidePainter:
    parts: dict[str, bytes]
    size: PreviewSize
    fonts: dict[Any, Any]
    look: SlideLook
    canvas: Any
    draw: Any
    slide_number: str
    shapes_left: int = field(default=_MAX_NODES_PER_SLIDE)


@dataclass(frozen=True)
class SlideLayer:
    """The master, the layout or the slide itself; the first two are drawn without their placeholders."""

    rels: dict[str, str]
    skip_placeholders: bool


@dataclass(frozen=True)
class Placement:
    """Where the coordinates of a group fall on the slide."""

    x: float = 0.0
    y: float = 0.0
    x_scale: float = 1.0
    y_scale: float = 1.0

    def box(
        self, size: PreviewSize, x: float, y: float, w: float, h: float
    ) -> tuple[float, float, float, float]:
        """The left, top, width and height in pixels."""
        return (
            (self.x + x * self.x_scale) * size.x_scale,
            (self.y + y * self.y_scale) * size.y_scale,
            (w * self.x_scale) * size.x_scale,
            (h * self.y_scale) * size.y_scale,
        )
