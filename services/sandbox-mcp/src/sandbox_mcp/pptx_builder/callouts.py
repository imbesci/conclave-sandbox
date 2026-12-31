from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.colors import _tone_color, _tone_scheme
from sandbox_mcp.pptx_builder.icons import PackIconContext, _emit_icon_shapes
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _render_callout(
    seq: _ShapeSeq,
    callout: Any,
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
    if isinstance(callout, dict):
        title = str(callout.get("title") or callout.get("label") or "").strip()
        text = str(callout.get("text") or callout.get("body") or "").strip()
        tone = callout.get("tone")
        tone_clr = _tone_color(theme, tone)
        tone_sch = _tone_scheme(theme, tone)
        raw_ic = callout.get("icon")
        if raw_ic is False:
            icon_req: str | None = None
        elif isinstance(raw_ic, str) and raw_ic.strip():
            icon_req = raw_ic.strip()
        else:
            t_low = str(tone or "").strip().lower()
            icon_req = {
                "positive": "check_circle",
                "good": "check_circle",
                "warning": "alert_triangle",
                "warn": "alert_triangle",
                "caution": "alert_triangle",
                "negative": "alert_circle",
                "risk": "alert_triangle",
                "alert": "alert_circle",
            }.get(t_low)
    else:
        title, text, tone_clr, tone_sch, icon_req = (
            "Key Takeaway",
            str(callout).strip(),
            theme.accent,
            _tone_scheme(theme, None),
            None,
        )
    if not text:
        return []
    s = _canvas_scale(theme)
    line = f"**{title}:** {text}" if title else text
    shapes = [
        _rect_shape(
            seq,
            "CalloutBg",
            x,
            y,
            w,
            h,
            fill=theme.accent_soft,
            border=theme.border,
            border_w=_sc(9525, s),
            rounded=True,
            radius_adj=5000,
        ),
        _rect_shape(
            seq,
            "CalloutStripe",
            x + _sc(36_000, s),
            y + _sc(72_000, s),
            _sc(52_000, s),
            max(_sc(100_000, s), h - _sc(144_000, s)),
            fill=tone_clr,
            fill_scheme=tone_sch,
            theme=theme,
        ),
    ]
    text_x = x + _sc(105_000, s)
    if icon_req:
        ic_sz = min(_sc(320_000, s), max(_sc(220_000, s), int(h * 0.44)))
        ic_x = x + _sc(145_000, s)
        ic_y = y + (h - ic_sz) // 2
        ic_clr = f"scheme:{tone_sch}" if (tone_sch and theme.use_scheme_clr) else tone_clr
        ic_shapes = _emit_icon_shapes(
            seq,
            icon_req,
            ic_x,
            ic_y,
            ic_sz,
            color=ic_clr,
            name_prefix="CalloutIcon",
            pack_icon_ctx=pack_icon_ctx,
            extra_rels=extra_rels,
            media_out=media_out,
            media_counter=media_counter,
            warnings=warnings,
        )
        if ic_shapes:
            shapes.extend(ic_shapes)
            text_x = ic_x + ic_sz + _sc(95_000, s)
    avail_txt_w = max(400_000, (x + w) - text_x - _sc(240_000, s))
    c_sz = _estimate_fit_font_sz(
        [line],
        avail_txt_w,
        max(_sc(260_000, s), h - _sc(120_000, s)),
        base_sz=_fs(1150, s),
        min_sz=_fs(900, s),
        line_mult=1.18,
        extra_para_pt=0.0,
    )
    shapes.append(
        _text_shape(
            seq,
            "CalloutText",
            text_x,
            y,
            max(400_000, (x + w) - text_x),
            h,
            [
                _para(
                    line,
                    sz=c_sz,
                    color=theme.text,
                    bold_color=theme.title,
                    ln_spc_pct=116_000,
                    font=theme.body_font,
                )
            ],
            l_ins=_sc(95_000, s),
            r_ins=_sc(145_000, s),
            t_ins=_sc(60_000, s),
            b_ins=_sc(60_000, s),
            anchor="ctr",
        )
    )
    return shapes
