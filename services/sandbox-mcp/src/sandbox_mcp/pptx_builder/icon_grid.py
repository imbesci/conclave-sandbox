from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.colors import _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.icons import PackIconContext, _emit_icon_shapes
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_icons.names import resolve_icon_name


def _tallest_card(cards, s, card_w, max_need):
    for item in cards:
        hdr = str(item.get("heading") or item.get("title") or item.get("label") or "").strip()
        desc = str(item.get("text") or item.get("body") or item.get("description") or "").strip()
        raw_b = item.get("bullets") or item.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []
        est = (
            _sc(820_000, s)
            + _estimate_text_block_h_emu(
                [hdr], card_w - _sc(320_000, s), sz_hundredths=_fs(1400, s), bold=True
            )
            + _estimate_text_block_h_emu(
                ([desc] if desc else []) + bullets, card_w - _sc(340_000, s), sz_hundredths=_fs(1200, s)
            )
            + _sc(360_000, s)
        )
        max_need = max(max_need, est)
    return max_need


def _add_card_background(
    seq: _ShapeSeq, theme: DeckTheme, s, card_w, card_h, shapes: list[str], idx, cx, cy
) -> None:
    shapes.append(
        _rect_shape(
            seq,
            f"GridCard_{idx}",
            cx,
            cy,
            card_w,
            card_h,
            fill=theme.surface,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=4500,
        )
    )


def _add_card_content(
    seq: _ShapeSeq,
    theme: DeckTheme,
    s,
    rows_n,
    card_w,
    card_h,
    hdr,
    desc,
    bullets,
    shapes: list[str],
    idx,
    cx,
    cy,
    tone_clr,
    tone_sch,
    ic_sz,
) -> None:
    if rows_n == 2:
        gh_w = max(400_000, card_w - _sc(310_000, s) - ic_sz - _sc(120_000, s))
        gh_sz = _estimate_fit_font_sz(
            [hdr], gh_w, ic_sz + _sc(40_000, s), base_sz=_fs(1350, s), min_sz=_fs(1050, s), bold=True
        )
        shapes.append(
            _text_shape(
                seq,
                f"GridHdr_{idx}",
                cx + _sc(165_000, s) + ic_sz + _sc(120_000, s),
                cy + _sc(150_000, s),
                gh_w,
                ic_sz + _sc(40_000, s),
                [
                    _para(
                        hdr,
                        sz=gh_sz,
                        color=theme.title,
                        bold=True,
                        parse_bold=False,
                        font=theme.heading_font,
                    )
                ],
                anchor="ctr",
            )
        )
        text_y = cy + _sc(165_000, s) + ic_sz + _sc(85_000, s)
        paras: list[str] = []
    else:
        text_y = cy + _sc(165_000, s) + ic_sz + _sc(125_000, s)
        paras = [
            _para(
                hdr,
                sz=_fs(1450, s),
                color=theme.title,
                bold=True,
                spc_aft=_fs(700, s),
                parse_bold=False,
                font=theme.heading_font,
            )
        ]

    body_h = max(_sc(400_000, s), (cy + card_h) - text_y - _sc(115_000, s))
    fit_sz = _estimate_fit_font_sz(
        ([desc] if desc else []) + bullets,
        max(300_000, card_w - _sc(330_000, s)),
        body_h,
        base_sz=_fs(1150 if rows_n == 2 else 1250, s),
        min_sz=_fs(900, s),
        extra_para_pt=5.5 * s,
    )
    if desc:
        paras.append(
            _para(
                desc,
                sz=fit_sz,
                color=theme.text,
                bold_color=theme.title,
                spc_aft=_fs(550, s),
                ln_spc_pct=120_000,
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
                spc_aft=_fs(450, s),
                ln_spc_pct=116_000,
                bullet_color=tone_clr,
                bullet_scheme=tone_sch,
                font=theme.body_font,
                theme=theme,
            )
        )
    shapes.append(
        _text_shape(
            seq,
            f"GridBody_{idx}",
            cx,
            text_y,
            card_w,
            max(_sc(300_000, s), (cy + card_h) - text_y),
            paras,
            l_ins=_sc(165_000, s),
            r_ins=_sc(155_000, s),
            t_ins=_sc(40_000, s),
            b_ins=_sc(115_000, s),
            anchor="t",
        )
    )


def _render_icon_grid(
    seq: _ShapeSeq,
    items: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
    *,
    pack_icon_ctx: PackIconContext | None = None,
    extra_rels: list[tuple[str, str]] | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    warnings: list[str] | None = None,
) -> list[str]:
    """Render a 2–6 card executive icon grid (2x1, 3x1, 4x1, 2x2, 3x2) with themed vector or corporate pack icons."""
    cards = items[:6]
    if not cards:
        return []
    s = _canvas_scale(theme)
    n = len(cards)
    if n <= 3:
        cols_n, rows_n = n, 1
    elif n == 4:
        cols_n, rows_n = 2, 2
    else:
        cols_n, rows_n = 3, 2

    gap_x = _sc(210_000, s)
    gap_y = _sc(210_000, s)
    card_w = (w - gap_x * (cols_n - 1)) // cols_n
    card_h = (h - gap_y * (rows_n - 1)) // rows_n
    y_start = y
    if rows_n == 1:
        max_need = 0
        max_need = _tallest_card(cards, s, card_w, max_need)
        if max_need < int(h * 0.76):
            card_h = max(int(h * 0.56), min(h, max_need + _sc(200_000, s)))
            y_start = y + max(0, (h - card_h) // 2)

    shapes: list[str] = []
    for idx, item in enumerate(cards):
        ri = idx // cols_n
        ci = idx % cols_n
        cx = x + ci * (card_w + gap_x)
        cy = y_start + ri * (card_h + gap_y)

        hdr = str(
            item.get("heading") or item.get("title") or item.get("label") or f"Pillar {idx + 1}"
        ).strip()
        desc = str(item.get("text") or item.get("body") or item.get("description") or "").strip()
        raw_b = item.get("bullets") or item.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []
        tone_clr = (
            _tone_color(theme, item.get("tone"))
            if item.get("tone")
            else (theme.accent if idx % 2 == 0 else theme.chart_palette[idx % len(theme.chart_palette)])
        )
        tone_sch = _tone_scheme(theme, item.get("tone")) if (item.get("tone") or idx == 0) else None
        raw_icon = item.get("icon") or hdr
        fallback_ic = resolve_icon_name(hdr) or "layers"

        _add_card_background(seq, theme, s, card_w, card_h, shapes, idx, cx, cy)
        shapes.append(
            _rect_shape(
                seq,
                f"GridBar_{idx}",
                cx + _sc(90_000, s),
                cy,
                max(100_000, card_w - _sc(180_000, s)),
                _sc(44_000, s),
                fill=tone_clr,
                fill_scheme=tone_sch,
                theme=theme,
            )
        )

        ic_sz = min(_sc(460_000, s), max(_sc(300_000, s), int(card_h * 0.24)))
        ic_clr = f"scheme:{tone_sch}" if (tone_sch and theme.use_scheme_clr) else tone_clr
        shapes.extend(
            _emit_icon_shapes(
                seq,
                raw_icon,
                cx + _sc(165_000, s),
                cy + _sc(155_000, s),
                ic_sz,
                color=ic_clr,
                badge_fill=theme.accent_soft,
                name_prefix=f"GridIcon_{idx}",
                fallback_builtin=fallback_ic,
                pack_icon_ctx=pack_icon_ctx,
                extra_rels=extra_rels,
                media_out=media_out,
                media_counter=media_counter,
                warnings=warnings,
            )
        )

        _add_card_content(
            seq,
            theme,
            s,
            rows_n,
            card_w,
            card_h,
            hdr,
            desc,
            bullets,
            shapes,
            idx,
            cx,
            cy,
            tone_clr,
            tone_sch,
            ic_sz,
        )
    return shapes
