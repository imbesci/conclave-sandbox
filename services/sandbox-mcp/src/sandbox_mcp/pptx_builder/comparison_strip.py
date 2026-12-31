from __future__ import annotations

from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _measure_comparison_strip(s, rem_h, strip_bar_h, left_b, right_b, half_w):
    hdr_h = _sc(360_000, s)
    fit_sz = _estimate_fit_font_sz(
        left_b if len(left_b) >= len(right_b) else right_b,
        max(300_000, half_w - _sc(180_000, s)),
        max(_sc(400_000, s), rem_h - strip_bar_h - hdr_h - _sc(240_000, s)),
        base_sz=_fs(1150, s),
        min_sz=_fs(900, s),
        extra_para_pt=5.5 * s,
    )
    need_l = _estimate_text_block_h_emu(
        left_b,
        max(300_000, half_w - _sc(180_000, s)),
        sz_hundredths=fit_sz,
        spc_aft_hundredths=_fs(550, s),
    )
    need_r = _estimate_text_block_h_emu(
        right_b,
        max(300_000, half_w - _sc(180_000, s)),
        sz_hundredths=fit_sz,
        spc_aft_hundredths=_fs(550, s),
    )
    strip_h = min(
        rem_h,
        max(_sc(1_050_000, s), strip_bar_h + hdr_h + max(need_l, need_r) + _sc(340_000, s)),
    )
    return hdr_h, fit_sz, strip_h


def _add_strip_card(
    seq: _ShapeSeq, box_x: int, box_w: int, theme: DeckTheme, s, shapes: list[str], strip_h, strip_y
) -> None:
    shapes.append(
        _rect_shape(
            seq,
            "TblSideCard",
            box_x,
            strip_y,
            box_w,
            strip_h,
            fill=theme.surface,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=3800,
        )
    )


def _add_strip_bar(
    seq: _ShapeSeq, box_x: int, box_w: int, theme: DeckTheme, s, shapes: list[str], strip_bar_h, strip_y
) -> None:
    shapes.append(
        _rect_shape(
            seq,
            "TblSideBar",
            box_x + _sc(95_000, s),
            strip_y,
            max(100_000, box_w - _sc(190_000, s)),
            strip_bar_h,
            fill=theme.accent,
            fill_scheme="accent1",
            theme=theme,
        )
    )


def _add_strip_heading(
    seq: _ShapeSeq,
    box_x: int,
    box_w: int,
    theme: DeckTheme,
    s,
    shapes: list[str],
    strip_bar_h,
    hdr_sz,
    hdr_h,
    strip_y,
) -> None:
    shapes.append(
        _text_shape(
            seq,
            "TblSideHdr",
            box_x + _sc(170_000, s),
            strip_y + strip_bar_h + _sc(85_000, s),
            box_w - _sc(340_000, s),
            hdr_h,
            [
                _para(
                    "Key Actions & Highlights",
                    sz=hdr_sz,
                    color=theme.title,
                    bold=True,
                    parse_bold=False,
                    font=theme.heading_font,
                )
            ],
        )
    )
