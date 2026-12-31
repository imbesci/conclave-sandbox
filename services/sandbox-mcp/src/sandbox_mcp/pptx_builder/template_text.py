from __future__ import annotations

from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _fs, _sc
from sandbox_mcp.pptx_templates.layouts import PlaceholderSpec


def _safe_placeholder_title_sz(
    ph: PlaceholderSpec, text: str, *, scale: float, is_cover: bool = False
) -> int | None:
    """Return a capped explicit `sz` ONLY if a native placeholder title would overflow `(ph.cx, ph.cy)` at typical
    PowerPoint heading sizes; otherwise return `None` to inherit the layout's native font size untouched."""
    if ph.cx <= 0 or ph.cy <= 0 or not text:
        return None
    assumed_sz = _fs(4000 if is_cover else 2800, scale)
    est_h = _estimate_text_block_h_emu(
        [text], max(200_000, ph.cx - _sc(180_000, scale)), sz_hundredths=assumed_sz, line_mult=1.18, bold=True
    )
    if est_h <= int(ph.cy * 0.94):
        return None
    return _estimate_fit_font_sz(
        [text],
        max(200_000, ph.cx - _sc(180_000, scale)),
        max(200_000, ph.cy - _sc(80_000, scale)),
        base_sz=assumed_sz,
        min_sz=_fs(1400, scale),
        line_mult=1.15,
        extra_para_pt=0.0,
        bold=True,
    )


def _safe_placeholder_footer_sz(ph: PlaceholderSpec, text: str, *, scale: float) -> int | None:
    """Ensure narrow template footer placeholders never wrap past their single-line height."""
    if ph.cx <= 0 or ph.cy <= 0 or not text:
        return None
    avail_w = max(200_000, ph.cx - _sc(180_000, scale))
    avail_h = max(140_000, ph.cy - _sc(60_000, scale))
    assumed_sz = _fs(1000, scale)
    est_h = _estimate_text_block_h_emu([text], avail_w, sz_hundredths=assumed_sz, line_mult=1.18)
    if est_h <= avail_h:
        return None
    return _estimate_fit_font_sz(
        [text],
        avail_w,
        avail_h,
        base_sz=assumed_sz,
        min_sz=_fs(750, scale),
        line_mult=1.14,
        extra_para_pt=0.0,
    )
