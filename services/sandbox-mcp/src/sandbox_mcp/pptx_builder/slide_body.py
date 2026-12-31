from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.assets import SlideImageAsset
from sandbox_mcp.pptx_builder.callouts import _render_callout
from sandbox_mcp.pptx_builder.cards import _render_column_cards
from sandbox_mcp.pptx_builder.chart_fallback import _render_vector_fallback_chart
from sandbox_mcp.pptx_builder.charts import _render_chart_png
from sandbox_mcp.pptx_builder.comparison_strip import (
    _add_strip_bar,
    _add_strip_card,
    _add_strip_heading,
    _measure_comparison_strip,
)
from sandbox_mcp.pptx_builder.icon_grid import _render_icon_grid
from sandbox_mcp.pptx_builder.icons import PackIconContext, _next_extra_rid
from sandbox_mcp.pptx_builder.image_and_chart import _add_chart_card, _add_image_and_side_content
from sandbox_mcp.pptx_builder.kpi_strip import _render_kpi_strip
from sandbox_mcp.pptx_builder.pictures import _pic_shape
from sandbox_mcp.pptx_builder.plain_body import _add_plain_text_body, _add_table_with_footnote
from sandbox_mcp.pptx_builder.process_steps import _render_process_steps
from sandbox_mcp.pptx_builder.shapes import _para, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.side_panels import (
    _add_side_panel_beside_cards,
    _add_table_beside_text,
    _side_text_paragraphs,
    _table_col_count,
)
from sandbox_mcp.pptx_builder.tables import _table_shape, _table_shape_sized
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import relative_luminance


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
        _add_image_and_side_content(
            seq,
            box_x,
            box_w,
            theme,
            media_out,
            media_counter,
            extra_rels,
            slide_image,
            s,
            shapes,
            cur_y,
            table,
            bullets,
            text,
            avail_h,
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
            _add_chart_card(seq, box_x, theme, s, shapes, cur_y, avail_h, chart_w, chart_card_fill)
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
                _add_side_panel_beside_cards(
                    seq, theme, s, shapes, cur_y, bullets, text, avail_h, side_x, side_w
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
                    hdr_h, fit_sz, strip_h = _measure_comparison_strip(
                        s, rem_h, strip_bar_h, left_b, right_b, half_w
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
                _add_strip_card(seq, box_x, box_w, theme, s, shapes, strip_h, strip_y)
                _add_strip_bar(seq, box_x, box_w, theme, s, shapes, strip_bar_h, strip_y)
                _add_strip_heading(seq, box_x, box_w, theme, s, shapes, strip_bar_h, hdr_sz, hdr_h, strip_y)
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
                    s_paras = _side_text_paragraphs(theme, s, bullets, text, fit_sz)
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
                _add_table_beside_text(
                    seq,
                    box_x,
                    box_w,
                    theme,
                    s,
                    shapes,
                    cur_y,
                    table,
                    bullets,
                    text,
                    avail_h,
                    side_by_side_tbl_w,
                )
        else:
            _add_table_with_footnote(seq, box_x, box_w, theme, s, shapes, cur_y, table, avail_h)
    elif columns:
        shapes.extend(_render_column_cards(seq, columns, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    elif len(bullets) >= 6 and not text:
        mid = (len(bullets) + 1) // 2
        auto_cols = [
            {"heading": "Key Points", "bullets": bullets[:mid]},
            {"heading": "Additional Detail", "bullets": bullets[mid:]},
        ]
        shapes.extend(_render_column_cards(seq, auto_cols, box_x, cur_y, box_w, avail_h, theme, **ic_kw))
    else:
        _add_plain_text_body(seq, box_x, box_w, theme, s, shapes, cur_y, bullets, text, avail_h)

    if sec["callout"] and callout_h > 0:
        shapes.extend(
            _render_callout(seq, sec["callout"], box_x, end_y + callout_gap, box_w, callout_h, theme, **ic_kw)
        )
    return shapes
