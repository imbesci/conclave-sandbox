from __future__ import annotations

import math
from dataclasses import dataclass

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_render.limits import (
    _MAX_CANVAS_HEIGHT,
    _MAX_CANVAS_PIXELS,
    _MAX_CANVAS_WIDTH,
    DEFAULT_PREVIEW_WIDTH,
)

_EMU_PER_POINT = 12_700.0


@dataclass(frozen=True)
class PreviewSize:
    """The size of a slide, in EMU, and of the picture drawn of it, in pixels."""

    slide_w: int
    slide_h: int
    width: int
    height: int

    @property
    def x_scale(self) -> float:
        return self.width / float(self.slide_w)

    @property
    def y_scale(self) -> float:
        return self.height / float(self.slide_h)

    @property
    def point(self) -> float:
        return _EMU_PER_POINT * self.y_scale

    @property
    def text_scale(self) -> float:
        """How much bigger default text is on this slide than on a 13.33 x 7.5 inch one."""
        return max(0.75, min(2.0, min(self.slide_w / 12_192_000.0, self.slide_h / 6_858_000.0)))


def _preview_size(slide_w: int, slide_h: int, width_px: int) -> PreviewSize:
    slide_w = max(914_400, slide_w)
    slide_h = max(914_400, slide_h)
    width = max(320, min(_MAX_CANVAS_WIDTH, _safe_int(width_px, DEFAULT_PREVIEW_WIDTH)))
    height = max(240, round(width * (slide_h / float(slide_w))))
    if height > _MAX_CANVAS_HEIGHT:
        width = max(160, round(width * (_MAX_CANVAS_HEIGHT / float(height))))
        height = _MAX_CANVAS_HEIGHT
    if width * height > _MAX_CANVAS_PIXELS:
        shrink = math.sqrt(_MAX_CANVAS_PIXELS / float(max(1, width * height)))
        width = max(160, round(width * shrink))
        height = max(160, round(height * shrink))
    return PreviewSize(slide_w, slide_h, width, height)
