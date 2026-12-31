from __future__ import annotations

from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.tables import _table_shape_sized
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _add_table_with_footnote(
    seq: _ShapeSeq, box_x: int, box_w: int, theme: DeckTheme, s, shapes: list[str], cur_y, table, avail_h
) -> None:
    fn = str(table.get("footnote") or "").strip()
    fn_h = _sc(280_000, s) if fn else 0
    t_max_h = avail_h - fn_h
    tbl_xml, actual_t_h = _table_shape_sized(seq, "DataTable", box_x, cur_y, box_w, t_max_h, table, theme)
    y_shift = max(0, (t_max_h - actual_t_h) // 3) if actual_t_h < int(t_max_h * 0.80) else 0
    if y_shift > 0:
        tbl_xml, actual_t_h = _table_shape_sized(
            seq, "DataTable", box_x, cur_y + y_shift, box_w, t_max_h - y_shift, table, theme
        )
    shapes.append(tbl_xml)
    if fn:
        shapes.append(
            _text_shape(
                seq,
                "TableFootnote",
                box_x,
                cur_y + y_shift + actual_t_h + _sc(55_000, s),
                box_w,
                _sc(240_000, s),
                [_para(fn, sz=_fs(900, s), color=theme.muted, parse_bold=False, font=theme.body_font)],
            )
        )


def _add_plain_text_body(
    seq: _ShapeSeq,
    box_x: int,
    box_w: int,
    theme: DeckTheme,
    s,
    shapes: list[str],
    cur_y,
    bullets,
    text,
    avail_h,
) -> None:
    if bullets or text:
        all_lines = ([text] if text else []) + bullets
        fit_sz = _estimate_fit_font_sz(
            all_lines,
            box_w - _sc(560_000, s),
            avail_h - _sc(400_000, s),
            base_sz=_fs(1400 if len(bullets) <= 4 else 1300, s),
            min_sz=_fs(950, s),
            extra_para_pt=8.0 * s,
        )
        need_h = _estimate_text_block_h_emu(
            all_lines, box_w - _sc(560_000, s), sz_hundredths=fit_sz, spc_aft_hundredths=_fs(800, s)
        ) + _sc(480_000, s)
        card_h = (
            avail_h
            if need_h >= int(avail_h * 0.76)
            else max(int(avail_h * 0.56), min(avail_h, need_h + _sc(220_000, s)))
        )
        card_y = cur_y + max(0, (avail_h - card_h) // 2)
        paras = []
        if text:
            paras.append(
                _para(
                    text,
                    sz=fit_sz,
                    color=theme.text,
                    bold_color=theme.title,
                    spc_aft=_fs(1000, s),
                    ln_spc_pct=128_000,
                    font=theme.body_font,
                )
            )
        for b in bullets:
            paras.append(
                _para(
                    b,
                    sz=fit_sz,
                    color=theme.text,
                    bold_color=theme.title,
                    spc_aft=_fs(800, s),
                    ln_spc_pct=122_000,
                    bullet_color=theme.accent,
                    bullet_scheme="accent1",
                    font=theme.body_font,
                    theme=theme,
                )
            )
        shapes.append(
            _rect_shape(
                seq,
                "ContentCard",
                box_x,
                card_y,
                box_w,
                card_h,
                fill=theme.surface,
                border=theme.border,
                border_w=_sc(9525, s),
                rounded=True,
                radius_adj=3200,
            )
        )
        shapes.append(
            _text_shape(
                seq,
                "ContentBody",
                box_x,
                card_y,
                box_w,
                card_h,
                paras,
                l_ins=_sc(240_000, s),
                r_ins=_sc(240_000, s),
                t_ins=_sc(200_000, s),
                b_ins=_sc(180_000, s),
                anchor="t",
            )
        )
