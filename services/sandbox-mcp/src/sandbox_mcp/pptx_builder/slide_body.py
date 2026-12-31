from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.assets import SlideImageAsset
from sandbox_mcp.pptx_builder.callouts import _render_callout
from sandbox_mcp.pptx_builder.cards import _render_column_cards
from sandbox_mcp.pptx_builder.chart_fallback import _render_vector_fallback_chart
from sandbox_mcp.pptx_builder.charts import _render_chart_png
from sandbox_mcp.pptx_builder.icon_grid import _render_icon_grid
from sandbox_mcp.pptx_builder.icons import PackIconContext, _next_extra_rid
from sandbox_mcp.pptx_builder.kpi_strip import _render_kpi_strip
from sandbox_mcp.pptx_builder.pictures import _pic_shape
from sandbox_mcp.pptx_builder.process_steps import _render_process_steps
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.tables import _table_shape, _table_shape_sized
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import relative_luminance
from sandbox_mcp.pptx_templates.images import fit_image_box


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


def _render_slide_body_components(
    seq: _ShapeSeq,
    sec: dict[str, Any],
    *,
    box_x: int,
    box_y: int,
    box_w: int,
    box_h: int,
    theme: DeckTheme,
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    extra_rels: list[tuple[str, str]],
    slide_image: SlideImageAsset | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    pack_icon_ctx: PackIconContext | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    """Render KPI strips, charts, tables, images, column cards, icon grids, process timelines, and callouts
    strictly inside `(box_x, box_y, box_w, box_h)` with canvas-scaled editorial proportions."""
    s = _canvas_scale(theme)
    shapes: list[str] = []
    cur_y = box_y
    end_y = box_y + box_h
    callout_gap = _sc(150_000, s)
    callout_h = 0
    if sec["callout"]:
        callout_h = min(_sc(680_000, s), max(_sc(480_000, s), int(box_h * 0.145)))
        end_y -= callout_h + callout_gap

    metrics = sec["metrics"]
    columns = sec["columns"]
    icon_items = sec["icon_items"]
    steps = sec["steps"]
    table = sec["table"]
    chart = sec["chart"]
    bullets = sec["bullets"]
    text = sec["text"]

    has_main_body = bool(columns or icon_items or steps or table or chart or slide_image or bullets or text)
    ic_kw = {
        "pack_icon_ctx": pack_icon_ctx,
        "extra_rels": extra_rels,
        "media_out": media_out,
        "media_counter": media_counter,
        "warnings": warnings,
    }

    if metrics:
        if not has_main_body and len(metrics) > 4:
            half = (len(metrics) + 1) // 2
            rgap = _sc(200_000, s)
            row_h = max(_sc(750_000, s), (end_y - cur_y - rgap) // 2)
            shapes.extend(_render_kpi_strip(seq, metrics[:half], box_x, cur_y, box_w, row_h, theme, **ic_kw))
            shapes.extend(
                _render_kpi_strip(
                    seq, metrics[half:], box_x, cur_y + row_h + rgap, box_w, row_h, theme, **ic_kw
                )
            )
            cur_y = end_y
        elif not has_main_body:
            kpi_h = min(_sc(2_200_000, s), max(_sc(950_000, s), end_y - cur_y))
            top_pad = max(0, ((end_y - cur_y) - kpi_h) // 2)
            shapes.extend(
                _render_kpi_strip(seq, metrics, box_x, cur_y + top_pad, box_w, kpi_h, theme, **ic_kw)
            )
            cur_y = end_y
        else:
            kpi_h = min(_sc(1_320_000, s), max(_sc(880_000, s), int((end_y - cur_y) * 0.27)))
            shapes.extend(_render_kpi_strip(seq, metrics, box_x, cur_y, box_w, kpi_h, theme, **ic_kw))
            cur_y += kpi_h + _sc(195_000, s)

    avail_h = max(_sc(800_000, s), end_y - cur_y)
    bg_is_tinted = (not theme.is_dark) and (relative_luminance(theme.bg) < 0.86)

    if slide_image is not None and not chart:
        has_side = bool(bullets or text or table)
        pos = (slide_image.position or "right").strip().lower()
        cap_h = _sc(250_000, s) if slide_image.caption else 0
        if has_side and pos in ("right", "left"):
            img_w = int(box_w * 0.48)
            gap = _sc(220_000, s)
            txt_w = box_w - img_w - gap
            img_x = (box_x + txt_w + gap) if pos == "right" else box_x
            txt_x = box_x if pos == "right" else (box_x + img_w + gap)
            img_y, img_h = cur_y, avail_h - cap_h
            txt_y, txt_h = cur_y, avail_h
        elif has_side and pos == "top":
            img_w, img_x = box_w, box_x
            img_h = int(avail_h * 0.56) - cap_h
            img_y = cur_y
            txt_x, txt_w = box_x, box_w
            txt_y = cur_y + img_h + cap_h + _sc(140_000, s)
            txt_h = max(_sc(500_000, s), (cur_y + avail_h) - txt_y)
        else:
            img_x, img_y, img_w, img_h = box_x, cur_y, box_w, avail_h - cap_h
            txt_x = txt_y = txt_w = txt_h = 0

        media_counter[0] += 1
        m_ext = "jpg" if slide_image.ext == "jpeg" else "png"
        m_name = f"slide_img{media_counter[0]}.{m_ext}"
        media_out.append((f"ppt/media/{m_name}", slide_image.data))
        rid = _next_extra_rid(extra_rels)
        extra_rels.append((rid, f"../media/{m_name}"))
        shapes.append(
            _rect_shape(
                seq,
                "ImageFrame",
                img_x,
                img_y,
                img_w,
                img_h,
                fill=theme.surface,
                border=theme.border,
                border_w=_sc(9525, s),
                rounded=True,
                radius_adj=2500,
            )
        )
        pad_i = _sc(45_000, s)
        px, py, pw, ph, srect = fit_image_box(
            slide_image.width_px,
            slide_image.height_px,
            img_x + pad_i,
            img_y + pad_i,
            max(100_000, img_w - 2 * pad_i),
            max(100_000, img_h - 2 * pad_i),
            fit=slide_image.fit,
        )
        shapes.append(_pic_shape(seq, "SlideImage", rid, px, py, pw, ph, src_rect=srect))
        if slide_image.caption:
            shapes.append(
                _text_shape(
                    seq,
                    "ImageCaption",
                    img_x,
                    img_y + img_h + _sc(30_000, s),
                    img_w,
                    cap_h - _sc(30_000, s),
                    [
                        _para(
                            slide_image.caption,
                            sz=_fs(900, s),
                            color=theme.muted,
                            align="ctr",
                            parse_bold=False,
                            font=theme.body_font,
                        )
                    ],
                )
            )
        if has_side and txt_w > 0:
            if table:
                shapes.append(_table_shape(seq, "ImgSideTable", txt_x, txt_y, txt_w, txt_h, table, theme))
            else:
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
    elif chart:
        has_side_text = bool(bullets or text or table)
        if has_side_text:
            chart_w = int(box_w * 0.58)
            gap = _sc(220_000, s)
            side_x = box_x + chart_w + gap
            side_w = box_w - chart_w - gap
        else:
            chart_w = box_w
            side_x, side_w = 0, 0

        png_bytes = _render_chart_png(chart, chart_w, avail_h, theme, custom_fonts=custom_fonts)
        if png_bytes:
            media_counter[0] += 1
            media_name = f"chart{media_counter[0]}.png"
            media_out.append((f"ppt/media/{media_name}", png_bytes))
            rid = _next_extra_rid(extra_rels)
            extra_rels.append((rid, f"../media/{media_name}"))
            chart_card_fill = theme.surface if bg_is_tinted else theme.bg
            pad_c = _sc(60_000, s)
            shapes.append(
                _rect_shape(
                    seq,
                    "ChartFrame",
                    box_x,
                    cur_y,
                    chart_w,
                    avail_h,
                    fill=chart_card_fill,
                    border=theme.border,
                    border_w=_sc(9525, s),
                    rounded=True,
                    radius_adj=3000,
                )
            )
            shapes.append(
                _pic_shape(
                    seq,
                    "ChartImg",
                    rid,
                    box_x + pad_c,
                    cur_y + pad_c,
                    chart_w - 2 * pad_c,
                    avail_h - 2 * pad_c,
                )
            )
        else:
            shapes.extend(_render_vector_fallback_chart(seq, chart, box_x, cur_y, chart_w, avail_h, theme))

        if has_side_text:
            if table:
                shapes.append(_table_shape(seq, "SideTable", side_x, cur_y, side_w, avail_h, table, theme))
            else:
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
    elif steps:
        shapes.extend(_render_process_steps(seq, steps, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif icon_items:
        shapes.extend(_render_icon_grid(seq, icon_items, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif table:
        if bullets or text:
            ncols = _table_col_count(table)
            side_by_side_tbl_w = int(box_w * 0.62)
            stack_wide = ncols >= 6 or (side_by_side_tbl_w / max(1, ncols) < _sc(1_220_000, s))
            if stack_wide:
                stack_gap = _sc(200_000, s)
                max_tbl_h = int(avail_h * 0.58)
                tbl_xml, actual_tbl_h = _table_shape_sized(
                    seq, "DataTable", box_x, cur_y, box_w, max_tbl_h, table, theme
                )
                rem_h = max(_sc(900_000, s), avail_h - actual_tbl_h - stack_gap)
                strip_bar_h = _sc(46_000, s)
                use_two_col = (not text) and len(bullets) >= 3
                if use_two_col:
                    mid = (len(bullets) + 1) // 2
                    left_b, right_b = bullets[:mid], bullets[mid:]
                    col_gap = _sc(240_000, s)
                    half_w = (box_w - _sc(340_000, s) - col_gap) // 2
                    hdr_sz = _fs(1300, s)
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
                else:
                    hdr_sz = _fs(1300, s)
                    hdr_h = _sc(360_000, s)
                    all_s = ([text] if text else []) + bullets
                    fit_sz = _estimate_fit_font_sz(
                        all_s,
                        max(400_000, box_w - _sc(520_000, s)),
                        max(_sc(400_000, s), rem_h - strip_bar_h - hdr_h - _sc(240_000, s)),
                        base_sz=_fs(1150, s),
                        min_sz=_fs(900, s),
                        extra_para_pt=5.5 * s,
                    )
                    need_s = _estimate_text_block_h_emu(
                        all_s,
                        max(400_000, box_w - _sc(520_000, s)),
                        sz_hundredths=fit_sz,
                        spc_aft_hundredths=_fs(550, s),
                    )
                    strip_h = min(
                        rem_h, max(_sc(1_000_000, s), strip_bar_h + hdr_h + need_s + _sc(340_000, s))
                    )

                total_stack_h = actual_tbl_h + stack_gap + strip_h
                y_shift = max(0, (avail_h - total_stack_h) // 3) if total_stack_h < int(avail_h * 0.88) else 0
                if y_shift > 0:
                    tbl_xml, actual_tbl_h = _table_shape_sized(
                        seq, "DataTable", box_x, cur_y + y_shift, box_w, max_tbl_h, table, theme
                    )
                shapes.append(tbl_xml)
                strip_y = cur_y + y_shift + actual_tbl_h + stack_gap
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
                body_sy = strip_y + strip_bar_h + hdr_h + _sc(45_000, s)
                body_sh = max(_sc(300_000, s), (strip_y + strip_h) - body_sy - _sc(95_000, s))
                if use_two_col:
                    l_paras = [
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
                        for b in left_b
                    ]
                    r_paras = [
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
                        for b in right_b
                    ]
                    shapes.append(
                        _text_shape(
                            seq,
                            "TblSideTextL",
                            box_x + _sc(170_000, s),
                            body_sy,
                            half_w,
                            body_sh,
                            l_paras,
                            anchor="t",
                        )
                    )
                    shapes.append(
                        _text_shape(
                            seq,
                            "TblSideTextR",
                            box_x + _sc(170_000, s) + half_w + col_gap,
                            body_sy,
                            half_w,
                            body_sh,
                            r_paras,
                            anchor="t",
                        )
                    )
                else:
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
                    shapes.append(
                        _text_shape(
                            seq,
                            "TblSideText",
                            box_x + _sc(170_000, s),
                            body_sy,
                            box_w - _sc(340_000, s),
                            body_sh,
                            s_paras,
                            anchor="t",
                        )
                    )
            else:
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
        else:
            fn = str(table.get("footnote") or "").strip()
            fn_h = _sc(280_000, s) if fn else 0
            t_max_h = avail_h - fn_h
            tbl_xml, actual_t_h = _table_shape_sized(
                seq, "DataTable", box_x, cur_y, box_w, t_max_h, table, theme
            )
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
                        [
                            _para(
                                fn, sz=_fs(900, s), color=theme.muted, parse_bold=False, font=theme.body_font
                            )
                        ],
                    )
                )
    elif columns:
        shapes.extend(_render_column_cards(seq, columns, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif len(bullets) >= 6 and not text:
        mid = (len(bullets) + 1) // 2
        auto_cols = [
            {"heading": "Key Points", "bullets": bullets[:mid]},
            {"heading": "Additional Detail", "bullets": bullets[mid:]},
        ]
        shapes.extend(_render_column_cards(seq, auto_cols, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif bullets or text:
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

    if sec["callout"] and callout_h > 0:
        shapes.extend(
            _render_callout(seq, sec["callout"], box_x, end_y + callout_gap, box_w, callout_h, theme, **ic_kw)
        )
    return shapes
