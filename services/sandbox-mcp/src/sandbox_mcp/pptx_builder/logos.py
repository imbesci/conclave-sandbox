from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset
from sandbox_mcp.pptx_builder.pictures import _pic_shape
from sandbox_mcp.pptx_builder.slide_pen import Box, SlidePen
from sandbox_mcp.pptx_templates.images import fit_image_box

_CORNERS = ("bottom_right", "bottom_left", "top_right", "top_left")


def _add_logo(
    pen: SlidePen,
    logo: BrandLogoAsset | None,
    *,
    is_cover: bool,
    avoid: tuple[tuple[int, int, int, int], ...] = (),
    slide_label: str = "",
) -> int:
    """Place a corporate logo cleanly inside safe margins; avoids overlapping master logos or placeholders
    and reports relocation/omission via `warnings` (M8, N5). Returns the width it takes from the title."""
    if logo is None:
        return 0
    asked = "cover_default" if is_cover else (pen.theme.logo_position or "top_right").strip().lower()
    places = [asked, *(corner for corner in _CORNERS if corner != asked)]
    if is_cover:
        places = [asked, "top_right", "bottom_right", "bottom_left"]
    on_slide = f" on {slide_label}" if slide_label else ""
    warnings = pen.assets.warnings if pen.assets.warnings is not None else []
    for place in places:
        box = _logo_box(pen, logo, place, is_cover)
        if not any(_boxes_overlap(box, other) for other in avoid):
            break
    else:
        warnings.append(
            f"brand logo omitted{on_slide}: all corner positions overlapped template placeholders or master graphics"
        )
        return 0
    if place != asked:
        shown = "top_left" if is_cover else asked
        warnings.append(
            f"brand logo relocated from {shown!r} to {place!r}{on_slide} to avoid overlapping template elements"
        )
    rel_id = f"rId{10 + len(pen.rels)}"
    pen.rels.append((rel_id, logo.rel_target))
    pen.shapes.append(_pic_shape(pen.seq, "BrandLogo", rel_id, *box))
    return box.w + 220_000 if not is_cover and place == "top_right" else 0


def _logo_box(pen: SlidePen, logo: BrandLogoAsset, place: str, is_cover: bool) -> Box:
    slide_w, slide_h = pen.theme.slide_w, pen.theme.slide_h
    w = int(pen.theme.logo_width_in * pen.scale * 914_400)
    h = int((0.72 if is_cover else 0.50) * 914_400)
    left = max(457_200, int(slide_w * 0.052))
    right, bottom = slide_w - left - w, slide_h - h - 140_000
    x, y, align_x, align_y = {
        "cover_default": (left + 120_000, 420_000, "l", "t"),
        "bottom_right": (right, bottom, "r", "b"),
        "bottom_left": (left, bottom, "l", "b"),
        "top_left": (left, 180_000, "l", "t"),
    }.get(place, (right, 220_000, "r", "ctr"))
    fitted = fit_image_box(
        logo.width_px, logo.height_px, x, y, w, h, fit="contain", align_x=align_x, align_y=align_y
    )
    return Box(*fitted[:4])


def _boxes_overlap(a: tuple[int, int, int, int], b: tuple[int, int, int, int], pad: int = 30_000) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    if aw <= 0 or ah <= 0 or bw <= 0 or bh <= 0:
        return False
    return not (ax + aw + pad <= bx or bx + bw + pad <= ax or ay + ah + pad <= by or by + bh + pad <= ay)
