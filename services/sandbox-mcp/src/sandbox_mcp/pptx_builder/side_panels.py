from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.tables import _table_shape_sized
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _table_col_count(table: dict[str, Any]) -> int:
    cols = table.get("columns") or table.get("headers") or table.get("header") or table.get("cols") or []
    if cols:
        return len(cols)
    rows = table.get("rows") or []
    if rows:
        if isinstance(rows[0], dict):
            return len(rows[0])
        if isinstance(rows[0], (list, tuple)):
            return len(rows[0])
    return 1


def _add_side_text_beside_chart(
    seq: _ShapeSeq, theme: DeckTheme, s, shapes: list[str], bullets, text, txt_w, txt_x, txt_y, txt_h
) -> None:
    fit_sz = _estimate_fit_font_sz(
        ([text] if text else []) + bullets,
        txt_w - _sc(330_000, s),
        txt_h - _sc(260_000, s),
        base_sz=_fs(1200, s),
        min_sz=_fs(950, s),
        extra_para_pt=6.5 * s,
    )
    side_paras: list[str] = []
    if text:
        side_paras.append(
            _para(
                text,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(750, s),
                ln_spc_pct=122_000,
                font=theme.body_font,
            )
        )
    for b in bullets:
        side_paras.append(
            _para(
                b,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(650, s),
                ln_spc_pct=118_000,
                bullet_color=theme.accent,
                bullet_scheme="accent1",
                font=theme.body_font,
                theme=theme,
            )
        )
    shapes.append(
        _rect_shape(
            seq,
            "ImgSideCard",
            txt_x,
            txt_y,
            txt_w,
            txt_h,
            fill=theme.surface,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=4000,
        )
    )
    shapes.append(
        _text_shape(
            seq,
            "ImgSideBody",
            txt_x,
            txt_y,
            txt_w,
            txt_h,
            side_paras,
            l_ins=_sc(175_000, s),
            r_ins=_sc(165_000, s),
            t_ins=_sc(155_000, s),
            b_ins=_sc(135_000, s),
        )
    )


def _add_side_panel_beside_cards(
    seq: _ShapeSeq, theme: DeckTheme, s, shapes: list[str], cur_y, bullets, text, avail_h, side_x, side_w
) -> None:
    fit_sz = _estimate_fit_font_sz(
        ([text] if text else []) + bullets,
        side_w - _sc(340_000, s),
        avail_h - _sc(540_000, s),
        base_sz=_fs(1200, s),
        min_sz=_fs(900, s),
        extra_para_pt=6.0 * s,
    )
    side_paras = [
        _para(
            "Key Takeaways",
            sz=_fs(1350, s),
            color=theme.title,
            bold=True,
            spc_aft=_fs(800, s),
            parse_bold=False,
            font=theme.heading_font,
        )
    ]
    if text:
        side_paras.append(
            _para(
                text,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(700, s),
                ln_spc_pct=122_000,
                font=theme.body_font,
            )
        )
    for b in bullets:
        side_paras.append(
            _para(
                b,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(600, s),
                ln_spc_pct=118_000,
                bullet_color=theme.accent,
                bullet_scheme="accent1",
                font=theme.body_font,
                theme=theme,
            )
        )
    bar_h = _sc(48_000, s)
    shapes.append(
        _rect_shape(
            seq,
            "SideCard",
            side_x,
            cur_y,
            side_w,
            avail_h,
            fill=theme.surface,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=4000,
        )
    )
    shapes.append(
        _rect_shape(
            seq,
            "SideBar",
            side_x + _sc(95_000, s),
            cur_y,
            max(100_000, side_w - _sc(190_000, s)),
            bar_h,
            fill=theme.accent,
            fill_scheme="accent1",
            theme=theme,
        )
    )
    shapes.append(
        _text_shape(
            seq,
            "SideBody",
            side_x,
            cur_y + bar_h,
            side_w,
            avail_h - bar_h,
            side_paras,
            l_ins=_sc(165_000, s),
            r_ins=_sc(155_000, s),
            t_ins=_sc(145_000, s),
            b_ins=_sc(125_000, s),
        )
    )


def _side_text_paragraphs(theme: DeckTheme, s, bullets, text, fit_sz) -> list[str]:
    s_paras: list[str] = []
    if text:
        s_paras.append(
            _para(
                text,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(600, s),
                ln_spc_pct=120_000,
                font=theme.body_font,
            )
        )
    for b in bullets:
        s_paras.append(
            _para(
                b,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(500, s),
                ln_spc_pct=118_000,
                bullet_color=theme.accent,
                bullet_scheme="accent1",
                font=theme.body_font,
                theme=theme,
            )
        )
    return s_paras


def _add_side_panel_beside_image(
    seq: _ShapeSeq,
    theme: DeckTheme,
    s,
    shapes: list[str],
    bullets,
    text,
    fit_sz,
    side_x,
    side_w,
    bar_h,
    pair_h,
    pair_y,
) -> None:
    side_paras = [
        _para(
            "Highlights",
            sz=_fs(1350, s),
            color=theme.title,
            bold=True,
            spc_aft=_fs(800, s),
            parse_bold=False,
            font=theme.heading_font,
        )
    ]
    if text:
        side_paras.append(
            _para(
                text,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(700, s),
                ln_spc_pct=122_000,
                font=theme.body_font,
            )
        )
    for b in bullets:
        side_paras.append(
            _para(
                b,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(600, s),
                ln_spc_pct=118_000,
                bullet_color=theme.accent,
                bullet_scheme="accent1",
                font=theme.body_font,
                theme=theme,
            )
        )
    shapes.append(
        _rect_shape(
            seq,
            "TblSideCard",
            side_x,
            pair_y,
            side_w,
            pair_h,
            fill=theme.surface,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=4000,
        )
    )
    shapes.append(
        _rect_shape(
            seq,
            "TblSideBar",
            side_x + _sc(95_000, s),
            pair_y,
            max(100_000, side_w - _sc(190_000, s)),
            bar_h,
            fill=theme.accent,
            fill_scheme="accent1",
            theme=theme,
        )
    )
    shapes.append(
        _text_shape(
            seq,
            "TblSideText",
            side_x,
            pair_y + bar_h,
            side_w,
            max(_sc(300_000, s), pair_h - bar_h),
            side_paras,
            l_ins=_sc(165_000, s),
            r_ins=_sc(155_000, s),
            t_ins=_sc(145_000, s),
            b_ins=_sc(125_000, s),
        )
    )


def _add_table_beside_text(
    seq: _ShapeSeq,
    box_x: int,
    box_w: int,
    theme: DeckTheme,
    s,
    shapes: list[str],
    cur_y,
    table,
    bullets,
    text,
    avail_h,
    side_by_side_tbl_w,
) -> None:
    tbl_w = side_by_side_tbl_w
    gap = _sc(220_000, s)
    side_x = box_x + tbl_w + gap
    side_w = box_w - tbl_w - gap
    bar_h = _sc(48_000, s)
    side_inner_w = max(300_000, side_w - _sc(340_000, s))
    all_s = ([text] if text else []) + bullets
    fit_sz = _estimate_fit_font_sz(
        all_s,
        max(260_000, side_inner_w - _sc(160_000, s)),
        avail_h - _sc(560_000, s),
        base_sz=_fs(1200, s),
        min_sz=_fs(900, s),
        extra_para_pt=6.0 * s,
    )
    need_side_h = (
        bar_h
        + _sc(480_000, s)
        + _estimate_text_block_h_emu(
            all_s,
            max(260_000, side_inner_w - _sc(160_000, s)),
            sz_hundredths=fit_sz,
            spc_aft_hundredths=_fs(600, s),
        )
        + _sc(340_000, s)
    )
    target_side_h = min(avail_h, max(int(avail_h * 0.46), need_side_h))
    tbl_xml, actual_tbl_h = _table_shape_sized(
        seq, "DataTable", box_x, cur_y, tbl_w, avail_h, table, theme, target_min_h=target_side_h
    )
    pair_h = min(avail_h, max(actual_tbl_h, target_side_h))
    y_shift = max(0, (avail_h - pair_h) // 3) if pair_h < int(avail_h * 0.86) else 0
    if y_shift > 0:
        tbl_xml, actual_tbl_h = _table_shape_sized(
            seq,
            "DataTable",
            box_x,
            cur_y + y_shift,
            tbl_w,
            avail_h - y_shift,
            table,
            theme,
            target_min_h=pair_h,
        )
    pair_y = cur_y + y_shift
    shapes.append(tbl_xml)
    _add_side_panel_beside_image(
        seq, theme, s, shapes, bullets, text, fit_sz, side_x, side_w, bar_h, pair_h, pair_y
    )
