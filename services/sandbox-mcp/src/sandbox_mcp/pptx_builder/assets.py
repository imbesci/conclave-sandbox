from __future__ import annotations

from dataclasses import dataclass, field

from sandbox_mcp.pptx_templates.layouts import HarvestedIcon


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


@dataclass
class PackIconContext:
    """Carries a corporate slide pack's harvested accessible icons so any slide component can clone them natively."""

    src_parts: dict[str, bytes]
    icons: list[HarvestedIcon]
    media_cache: dict[str, str] = field(default_factory=dict)
    used_icons: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class SlideAssets:
    """What a slide may use besides its theme, and the media files the deck has collected so far."""

    media_out: list[tuple[str, bytes]] = field(default_factory=list)
    media_counter: list[int] = field(default_factory=lambda: [0])
    custom_fonts: list[tuple[str, bytes]] | None = None
    pack_icons: PackIconContext | None = None
    warnings: list[str] | None = None
