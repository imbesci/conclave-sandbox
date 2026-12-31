from __future__ import annotations

import math
from typing import Any

MAX_PREVIEW_SLIDES = 6


DEFAULT_PREVIEW_WIDTH = 1200


_MAX_CANVAS_WIDTH = 1400


_MAX_CANVAS_HEIGHT = 1800


_MAX_CANVAS_PIXELS = 1_600_000


_MAX_EMBEDDED_IMAGE_PIXELS = 16_000_000


_MAX_EMBEDDED_IMAGE_DIM = 10_000


_MAX_OUTPUT_IMAGE_BYTES = 285_000


_MAX_NODES_PER_SLIDE = 500


_MAX_CUST_PATHS = 64


_MAX_CUST_CMDS = 512


def _local(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _safe_float(val: str | float | None, default: float = 0.0) -> float:
    if val is None:
        return default
    try:
        v = float(val)
        return v if math.isfinite(v) else default
    except (ValueError, TypeError, OverflowError):
        return default
