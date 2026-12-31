from __future__ import annotations

from sandbox_mcp.pptx_builder.assets import SlideImageAsset
from sandbox_mcp.pptx_builder.icons import _next_extra_rid
from sandbox_mcp.pptx_builder.pictures import _pic_shape
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.side_panels import _add_side_text_beside_chart
from sandbox_mcp.pptx_builder.tables import _table_shape
from sandbox_mcp.pptx_builder.theme_colors import _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.images import fit_image_box


def _add_image_and_side_content(
    seq: _ShapeSeq,
    box_x: int,
    box_w: int,
    theme: DeckTheme,
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    extra_rels: list[tuple[str, str]],
    slide_image: SlideImageAsset | None,
    s,
    shapes: list[str],
    cur_y,
    table,
    bullets,
    text,
    avail_h,
) -> None:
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
            _add_side_text_beside_chart(seq, theme, s, shapes, bullets, text, txt_w, txt_x, txt_y, txt_h)


def _add_chart_card(
    seq: _ShapeSeq,
    box_x: int,
    theme: DeckTheme,
    s,
    shapes: list[str],
    cur_y,
    avail_h,
    chart_w,
    chart_card_fill,
) -> None:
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
