from __future__ import annotations

from sandbox_mcp.pptx_builder.theme_colors import _sc


def _footer_rect_overlaps_any(
    x: int,
    y: int,
    w: int,
    h: int,
    boxes: tuple[tuple[int, int, int, int], ...],
    pad: int,
) -> bool:
    for bx, by, bw, bh in boxes:
        if x < bx + bw + pad and x + w > bx - pad and y < by + bh + pad and y + h > by - pad:
            return True
    return False


def _choose_non_colliding_footer_span(
    pref_x: int,
    pref_right: int,
    y: int,
    h: int,
    *,
    sw: int,
    mx: int,
    master_footer_boxes: tuple[tuple[int, int, int, int], ...],
    scale: float,
) -> tuple[int, int, str] | None:
    """Place a synthesized footer band `(x, w, align)` without overlapping left, center, or right
    master footer boxes (Low #5). Returns `None` if the bottom band is occupied on both sides."""
    pad = _sc(180_000, scale)
    min_w = _sc(1_800_000, scale)
    lx, rx = pref_x, pref_right
    for mfx, mfy, mfw, mfh in master_footer_boxes:
        if not (y < mfy + mfh + pad and y + h > mfy - pad):
            continue
        m_mid = mfx + mfw // 2
        if m_mid >= sw // 2:
            rx = min(rx, mfx - pad)
        else:
            lx = max(lx, mfx + mfw + pad)
    if rx - lx >= min_w and not _footer_rect_overlaps_any(lx, y, rx - lx, h, master_footer_boxes, pad // 2):
        algn = "r" if lx > sw * 0.45 else "l"
        return lx, rx - lx, algn
    alt_x = sw // 2 + pad
    alt_w = sw - mx - alt_x
    if alt_w >= min_w and not _footer_rect_overlaps_any(alt_x, y, alt_w, h, master_footer_boxes, pad // 2):
        return alt_x, alt_w, "r"
    return None
