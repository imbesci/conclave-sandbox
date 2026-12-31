from __future__ import annotations

import posixpath
from typing import Any

from sandbox_mcp.office.pptx.text_edits import _referenced_targets_across_rels
from sandbox_mcp.pptx_builder.assets import BrandLogoAsset as _PptxBrandLogoAsset
from sandbox_mcp.pptx_builder.assets import SlideImageAsset as _PptxSlideImageAsset
from sandbox_mcp.pptx_templates.images import validate_and_measure_image as _validate_pptx_image
from sandbox_mcp.pptx_templates.part_names import next_numbered_part as _next_pptx_part


def _prune_unused_brand_logos(parts: dict[str, bytes]) -> None:
    """Remove pre-registered `ppt/media/brand_logo*` parts if no slide ended up referencing them."""
    logo_parts = [p for p in parts if p.startswith("ppt/media/brand_logo")]
    if not logo_parts:
        return
    refs = _referenced_targets_across_rels(parts, exclude_rels=set())
    for lp in logo_parts:
        if lp not in refs:
            parts.pop(lp, None)


def _prepare_logo_assets(
    parts: dict[str, bytes],
    *,
    logo_bytes: bytes | None,
    logo_dark_bytes: bytes | None,
) -> tuple[_PptxBrandLogoAsset | None, _PptxBrandLogoAsset | None]:
    """Validate and deduplicate brand logo binaries into `ppt/media/` once per presentation."""
    light_asset: _PptxBrandLogoAsset | None = None
    dark_asset: _PptxBrandLogoAsset | None = None
    if logo_bytes:
        w, h, ext = _validate_pptx_image(logo_bytes)
        fext = "jpg" if ext == "jpeg" else "png"
        mpath = _next_pptx_part(parts, "ppt/media/brand_logo", f".{fext}")
        parts[mpath] = logo_bytes
        light_asset = _PptxBrandLogoAsset(
            media_path=mpath,
            rel_target=f"../media/{posixpath.basename(mpath)}",
            width_px=w,
            height_px=h,
            ext=ext,
        )
    if logo_dark_bytes:
        w, h, ext = _validate_pptx_image(logo_dark_bytes)
        fext = "jpg" if ext == "jpeg" else "png"
        mpath = _next_pptx_part(parts, "ppt/media/brand_logo_dark", f".{fext}")
        parts[mpath] = logo_dark_bytes
        dark_asset = _PptxBrandLogoAsset(
            media_path=mpath,
            rel_target=f"../media/{posixpath.basename(mpath)}",
            width_px=w,
            height_px=h,
            ext=ext,
        )
    return light_asset, dark_asset


def _make_slide_image_asset(
    raw_bytes: bytes | None, img_spec: dict[str, Any] | None
) -> _PptxSlideImageAsset | None:
    if not raw_bytes:
        return None
    w, h, ext = _validate_pptx_image(raw_bytes)
    spec = img_spec if isinstance(img_spec, dict) else {}
    return _PptxSlideImageAsset(
        data=raw_bytes,
        width_px=w,
        height_px=h,
        ext=ext,
        caption=str(spec.get("caption") or "").strip()[:160],
        position=str(spec.get("position") or "right").strip().lower(),
        fit=str(spec.get("fit") or "contain").strip().lower(),
    )
