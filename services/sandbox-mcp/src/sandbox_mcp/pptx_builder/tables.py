from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_builder.measures import _NUMERIC_CELL_RE
from sandbox_mcp.pptx_builder.shapes import _ShapeSeq
from sandbox_mcp.pptx_builder.text_fit import _estimate_wrapped_lines
from sandbox_mcp.pptx_builder.text_xml import _esc_attr, _esc_text
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import relative_luminance


def _is_numeric_col(rows: list[list[Any]], col_idx: int) -> bool:
    non_empty = [
        str(r[col_idx]).strip()
        for r in rows
        if col_idx < len(r) and str(r[col_idx]).strip() not in ("", "-", "—", "N/A")
    ]
    if not non_empty:
        return False
    hits = sum(1 for v in non_empty if _NUMERIC_CELL_RE.match(v))
    return hits >= max(1, int(len(non_empty) * 0.7))


def _table_rows_xml(
    theme: DeckTheme,
    s,
    columns,
    ncols,
    rows: list[list[str]],
    has_total,
    numeric_cols,
    nrows,
    mar_lr,
    mar_tb,
    hdr_sz,
    body_sz,
    hdr_h,
    row_heights: list[int],
) -> list[str]:
    hdr_font = _esc_attr(theme.heading_font)
    body_font = _esc_attr(theme.body_font)
    bg_is_tinted = (not theme.is_dark) and (relative_luminance(theme.bg) < 0.86)
    row_base_bg = theme.surface if bg_is_tinted else theme.bg
    ln_hdr_w = _sc(19_050, s)
    ln_row_w = _sc(9_525, s)

    def _cell(
        val: str,
        *,
        align: str,
        fill: str,
        fg: str,
        sz: int,
        font_esc: str,
        bold: bool = False,
        top_border: str | None = None,
        bot_border: str | None = None,
        bot_w: int = ln_row_w,
    ) -> str:
        b_attr = ' b="1"' if bold else ""
        ln_t = (
            f'<a:lnT w="{ln_hdr_w}"><a:solidFill><a:srgbClr val="{top_border}"/></a:solidFill></a:lnT>'
            if top_border
            else "<a:lnT><a:noFill/></a:lnT>"
        )
        ln_b = (
            f'<a:lnB w="{bot_w}"><a:solidFill><a:srgbClr val="{bot_border}"/></a:solidFill></a:lnB>'
            if bot_border
            else "<a:lnB><a:noFill/></a:lnB>"
        )
        return (
            "<a:tc>"
            '<a:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>'
            f'<a:p><a:pPr algn="{align}"/>'
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{sz}"{b_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{fg}"/></a:solidFill>'
            f'<a:latin typeface="{font_esc}"/><a:cs typeface="{font_esc}"/></a:rPr>'
            f"<a:t>{_esc_text(val)}</a:t>"
            "</a:r></a:p></a:txBody>"
            f'<a:tcPr marL="{mar_lr}" marR="{mar_lr}" marT="{mar_tb}" marB="{mar_tb}" anchor="ctr">'
            "<a:lnL><a:noFill/></a:lnL><a:lnR><a:noFill/></a:lnR>"
            f"{ln_t}{ln_b}"
            f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
            "</a:tcPr>"
            "</a:tc>"
        )

    tr_xml: list[str] = [
        f'<a:tr h="{hdr_h}">'
        + "".join(
            _cell(
                columns[ci],
                align="r" if numeric_cols[ci] else "l",
                fill=theme.table_hdr_bg,
                fg=theme.table_hdr_fg,
                sz=hdr_sz,
                font_esc=hdr_font,
                bold=True,
                bot_border=theme.accent,
                bot_w=ln_hdr_w,
            )
            for ci in range(ncols)
        )
        + "</a:tr>"
    ]
    for ri, row in enumerate(rows):
        is_tot = has_total and ri == nrows - 1
        bg = theme.table_total_bg if is_tot else (theme.table_zebra if ri % 2 == 1 else row_base_bg)
        fg = theme.title if is_tot else theme.text
        tr_xml.append(
            f'<a:tr h="{row_heights[ri]}">'
            + "".join(
                _cell(
                    row[ci],
                    align="r" if numeric_cols[ci] else "l",
                    fill=bg,
                    fg=fg,
                    sz=body_sz,
                    font_esc=body_font,
                    bold=is_tot or (ci == 0 and nrows <= 12),
                    top_border=theme.accent if is_tot else None,
                    bot_border=theme.border,
                )
                for ci in range(ncols)
            )
            + "</a:tr>"
        )
    return tr_xml


def _table_shape_sized(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    table: dict[str, Any],
    theme: DeckTheme,
    *,
    target_min_h: int = 0,
) -> tuple[str, int]:
    s = _canvas_scale(theme)
    raw_rows = list(table.get("rows") or [])
    columns = [
        str(c)
        for c in (
            table.get("columns") or table.get("headers") or table.get("header") or table.get("cols") or []
        )
    ]
    if raw_rows and isinstance(raw_rows[0], dict):
        if not columns:
            columns = [str(k) for k in raw_rows[0]]
        raw_rows = [[r.get(c, "") if isinstance(r, dict) else "" for c in columns] for r in raw_rows]
    if not columns and raw_rows:
        columns = [f"Col {i + 1}" for i in range(len(raw_rows[0]))]
    ncols = max(1, len(columns))
    rows: list[list[str]] = [
        [str(v) if v is not None else "" for v in (list(r) + [""] * max(0, ncols - len(r)))[:ncols]]
        for r in raw_rows
    ]

    has_total = bool(table.get("total_row"))
    if not has_total and rows:
        first_last = rows[-1][0].strip().lower()
        if first_last.startswith(("total", "subtotal", "portfolio total", "grand total", "net total")):
            has_total = True

    numeric_cols = [_is_numeric_col(rows, ci) for ci in range(ncols)]

    weights: list[float] = []
    for ci in range(ncols):
        lengths = [len(columns[ci])] + [len(r[ci]) for r in rows[:24]]
        lengths_sorted = sorted(lengths)
        p90 = lengths_sorted[int(0.9 * (len(lengths_sorted) - 1))]
        max_len = lengths_sorted[-1]
        eff_len = 0.45 * p90 + 0.55 * max_len
        if numeric_cols[ci]:
            weights.append(float(max(7.5, min(18.0, eff_len + 2.8))))
        else:
            weights.append(float(max(8.0, min(38.0, eff_len + 2.6))))
    w_sum = sum(weights) or 1.0
    col_widths = [max(int(cx * 0.06), int(cx * (w / w_sum))) for w in weights]
    cur_sum = sum(col_widths)
    if cur_sum != cx:
        scale_c = cx / max(1, cur_sum)
        col_widths = [max(1, round(w * scale_c)) for w in col_widths]
        col_widths[-1] += cx - sum(col_widths)
    grid_cols = "".join(f'<a:gridCol w="{w}"/>' for w in col_widths)

    nrows = len(rows)
    if nrows <= 6 and ncols <= 6:
        base_hdr_sz, base_body_sz = _fs(1150, s), _fs(1100, s)
    elif nrows <= 10 and ncols <= 8:
        base_hdr_sz, base_body_sz = _fs(1050, s), _fs(1000, s)
    else:
        base_hdr_sz, base_body_sz = _fs(950, s), _fs(900, s)

    mar_lr = _sc(91_440, s)
    mar_tb = _sc(52_000, s)
    min_body_sz = _fs(800, s)

    hdr_sz, body_sz = base_hdr_sz, base_body_sz
    hdr_h = _sc(420_000, s)
    row_heights: list[int] = [_sc(360_000, s)] * nrows
    for step in range(8):
        cand_body = max(min_body_sz, base_body_sz - step * 50)
        cand_hdr = max(min_body_sz, base_hdr_sz - step * 50)
        h_lines = max(
            _estimate_wrapped_lines(
                columns[ci], max(120_000, col_widths[ci] - 2 * mar_lr), sz_hundredths=cand_hdr, bold=True
            )
            for ci in range(ncols)
        )
        c_hdr_h = max(
            _sc(400_000, s),
            round((h_lines * (cand_hdr / 100.0) * 1.24) * 12_700.0) + 2 * mar_tb + _sc(50_000, s),
        )
        c_row_hs: list[int] = []
        for row in rows:
            r_lines = max(
                _estimate_wrapped_lines(
                    row[ci],
                    max(120_000, col_widths[ci] - 2 * mar_lr),
                    sz_hundredths=cand_body,
                    bold=(ci == 0 and nrows <= 12),
                )
                for ci in range(ncols)
            )
            rh = max(
                _sc(340_000, s),
                round((r_lines * (cand_body / 100.0) * 1.22) * 12_700.0) + 2 * mar_tb + _sc(40_000, s),
            )
            c_row_hs.append(rh)
        hdr_sz, body_sz, hdr_h, row_heights = cand_hdr, cand_body, c_hdr_h, c_row_hs
        if hdr_h + sum(row_heights) <= cy or cand_body <= min_body_sz:
            break

    total_h = hdr_h + sum(row_heights)
    if total_h > cy and total_h > 0:
        shrink = cy / total_h
        hdr_h = max(_sc(260_000, s), int(hdr_h * shrink))
        row_heights = [max(_sc(200_000, s), int(rh * shrink)) for rh in row_heights]
        total_h = hdr_h + sum(row_heights)
    elif target_min_h > total_h and nrows > 0:
        cap_target = min(cy, target_min_h, hdr_h + nrows * _sc(640_000, s))
        extra = max(0, cap_target - total_h)
        if extra > 0:
            per_r = extra // nrows
            row_heights = [rh + per_r for rh in row_heights]
            total_h = hdr_h + sum(row_heights)

    tr_xml = _table_rows_xml(
        theme,
        s,
        columns,
        ncols,
        rows,
        has_total,
        numeric_cols,
        nrows,
        mar_lr,
        mar_tb,
        hdr_sz,
        body_sz,
        hdr_h,
        row_heights,
    )

    actual_h = min(cy, total_h)
    xml = (
        "<p:graphicFrame>"
        f'<p:nvGraphicFramePr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{actual_h}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_xml)}</a:tbl>'
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )
    return xml, actual_h


def _table_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    table: dict[str, Any],
    theme: DeckTheme,
) -> str:
    xml, _ = _table_shape_sized(seq, name, x, y, cx, cy, table, theme)
    return xml
