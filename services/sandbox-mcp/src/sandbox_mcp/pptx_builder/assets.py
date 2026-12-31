from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class BrandLogoAsset:
    """Validated raster logo ready for deduplicated embedding across slides."""

    media_path: str
    rel_target: str
    width_px: int
    height_px: int
    ext: str


@dataclass(frozen=True)
class SlideImageAsset:
    """Validated raster image resolved for a specific slide."""

    data: bytes
    width_px: int
    height_px: int
    ext: str
    caption: str = ""
    position: str = "right"
    fit: str = "contain"
