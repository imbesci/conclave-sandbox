from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import BrandLogoAsset
from sandbox_mcp.pptx_builder.shapes import _ShapeSeq
from sandbox_mcp.pptx_builder.text_xml import _esc_attr
from sandbox_mcp.pptx_templates.images import fit_image_box


def _pic_shape(
    seq: _ShapeSeq,
    name: str,
    rid: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    src_rect: tuple[int, int, int, int] | None = None,
) -> str:
    crop_xml = (
        f'<a:srcRect l="{src_rect[0]}" t="{src_rect[1]}" r="{src_rect[2]}" b="{src_rect[3]}"/>'
        if src_rect
        else ""
    )
    return (
        "<p:pic>"
        f'<p:nvPicPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/>{crop_xml}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</p:spPr>"
        "</p:pic>"
    )


def _boxes_overlap(
    a: tuple[int, int, int, int],
    b: tuple[int, int, int, int],
    pad: int = 30_000,
) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    if aw <= 0 or ah <= 0 or bw <= 0 or bh <= 0:
        return False
    return not (ax + aw + pad <= bx or bx + bw + pad <= ax or ay + ah + pad <= by or by + bh + pad <= ay)


def _place_logo(
    seq: _ShapeSeq,
    logo: BrandLogoAsset | None,
    extra_rels: list[tuple[str, str]],
    *,
    slide_w: int,
    slide_h: int,
    position: str,
    width_in: float,
    is_cover: bool = False,
    avoid_boxes: tuple[tuple[int, int, int, int], ...] = (),
    warnings: list[str] | None = None,
    slide_label: str = "",
) -> tuple[str | None, int]:
    """Place a corporate logo cleanly inside safe margins; avoids overlapping master logos or placeholders
    and reports relocation/omission via `warnings` (M8, N5)."""
    if logo is None:
        return None, 0
    max_w = int(width_in * 914_400)
    max_h = int((0.72 if is_cover else 0.50) * 914_400)
    margin_x = max(457_200, int(slide_w * 0.052))
    pos = (position or "top_right").strip().lower()

    def _slot_rect(p_key: str) -> tuple[int, int, int, int, str, str]:
        if is_cover and p_key == "cover_default":
            return margin_x + 120_000, 420_000, max_w, max_h, "l", "t"
        if p_key == "bottom_right":
            return slide_w - margin_x - max_w, slide_h - max_h - 140_000, max_w, max_h, "r", "b"
        if p_key == "bottom_left":
            return margin_x, slide_h - max_h - 140_000, max_w, max_h, "l", "b"
        if p_key == "top_left":
            return margin_x, 180_000, max_w, max_h, "l", "t"
        return slide_w - margin_x - max_w, 220_000, max_w, max_h, "r", "ctr"

    if is_cover:
        candidates = ["cover_default", "top_right", "bottom_right", "bottom_left"]
    else:
        candidates = [pos]
        for fb in ("bottom_right", "bottom_left", "top_right", "top_left"):
            if fb not in candidates:
                candidates.append(fb)

    chosen: tuple[str, int, int, int, int] | None = None
    for cand in candidates:
        bx, by, bw, bh, ax, ay = _slot_rect(cand)
        lx, ly, lw, lh, _ = fit_image_box(
            logo.width_px, logo.height_px, bx, by, bw, bh, fit="contain", align_x=ax, align_y=ay
        )
        if not avoid_boxes or not any(_boxes_overlap((lx, ly, lw, lh), ab) for ab in avoid_boxes):
            chosen = (cand, lx, ly, lw, lh)
            break
    ctx = f" on {slide_label}" if slide_label else ""
    if chosen is None:
        if warnings is not None:
            warnings.append(
                f"brand logo omitted{ctx}: all corner positions overlapped template placeholders or master graphics"
            )
        return None, 0

    cand_pos, lx, ly, lw, lh = chosen
    if avoid_boxes and cand_pos != candidates[0] and warnings is not None:
        orig_lbl = "top_left" if candidates[0] == "cover_default" else candidates[0]
        warnings.append(
            f"brand logo relocated from {orig_lbl!r} to {cand_pos!r}{ctx} to avoid overlapping template elements"
        )
    rid = f"rId{10 + len(extra_rels)}"
    extra_rels.append((rid, logo.rel_target))
    xml = _pic_shape(seq, "BrandLogo", rid, lx, ly, lw, lh)
    reserved_right = (lw + 220_000) if (not is_cover and cand_pos == "top_right") else 0
    return xml, reserved_right
