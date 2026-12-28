"""Executive 16:9 PowerPoint (.pptx) builder for Conclave sandbox deliverables.

Generates clean, widescreen (13.333" x 7.5") institutional decks with:
- Refined typography (Calibri/Carlito metric-compatible for PowerPoint & Extend-HQ WASM parity)
- Explicit margins, vertical alignment, line/paragraph spacing, and inline **bold** lead-in parsing
- Composable layouts: executive cover, section dividers, KPI stat cards, 2/3-column cards,
  auto-proportioned financial tables (auto numeric right-alignment & overflow-safe scaling),
  callout banners, and 220-DPI deterministic matplotlib charts (with pure-XML vector fallback)
- Forgiving schema normalization (heading/title, bullets/items/points/content, metrics/kpis/cards)
"""

from __future__ import annotations

import html as html_mod
import io
import math
import os
import re
from dataclasses import dataclass
from decimal import Decimal
from typing import Any

# 16:9 widescreen dimensions in EMU (1 inch = 914,400 EMU)
SLIDE_W = 12_192_000  # 13.333 in
SLIDE_H = 6_858_000   # 7.500 in
MARGIN_X = 640_000    # 0.70 in
CONTENT_W = SLIDE_W - 2 * MARGIN_X  # 10,912,000 (~11.93 in)

HEADER_RULE_Y = 1_160_000
BODY_TOP = 1_300_000
BODY_BOT = 6_260_000
BODY_H = BODY_BOT - BODY_TOP  # 4,960,000 (~5.42 in)
FOOTER_RULE_Y = 6_360_000
FOOTER_TEXT_Y = 6_410_000

_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f]")
_NUMERIC_CELL_RE = re.compile(
    r"^\s*[\+\-\(]?[\$€£¥]?\s*\d[\d,\.]*\s*(?:%|x|X|bps|bp|mm|m|M|b|B|k|K|bn|tn)?\)?\s*$"
)
_BOLD_SPAN_RE = re.compile(r"\*\*([^*]+)\*\*")


@dataclass(frozen=True)
class DeckTheme:
    name: str
    cover_bg: str
    cover_panel: str
    cover_sub: str
    cover_meta: str
    bg: str
    surface: str
    border: str
    accent: str
    accent_soft: str
    title: str
    text: str
    muted: str
    footer: str
    table_hdr_bg: str
    table_hdr_fg: str
    table_zebra: str
    table_total_bg: str
    positive: str
    negative: str
    warning: str
    chart_palette: tuple[str, ...]
    is_dark: bool = False


THEMES: dict[str, DeckTheme] = {
    "institutional": DeckTheme(
        name="institutional",
        cover_bg="0F172A",
        cover_panel="1E293B",
        cover_sub="CBD5E1",
        cover_meta="94A3B8",
        bg="FFFFFF",
        surface="F8FAFC",
        border="E2E8F0",
        accent="2563EB",
        accent_soft="EFF6FF",
        title="0F172A",
        text="1E293B",
        muted="64748B",
        footer="94A3B8",
        table_hdr_bg="0F172A",
        table_hdr_fg="FFFFFF",
        table_zebra="F8FAFC",
        table_total_bg="EFF6FF",
        positive="059669",
        negative="DC2626",
        warning="D97706",
        chart_palette=("2563EB", "0F172A", "059669", "D97706", "7C3AED", "0891B2"),
        is_dark=False,
    ),
    "midnight": DeckTheme(
        name="midnight",
        cover_bg="090E1A",
        cover_panel="111A2E",
        cover_sub="CBD5E1",
        cover_meta="94A3B8",
        bg="0B1120",
        surface="131C31",
        border="24324D",
        accent="38BDF8",
        accent_soft="162642",
        title="F8FAFC",
        text="E2E8F0",
        muted="94A3B8",
        footer="64748B",
        table_hdr_bg="1E293B",
        table_hdr_fg="F8FAFC",
        table_zebra="10182B",
        table_total_bg="172947",
        positive="34D399",
        negative="F87171",
        warning="FBBF24",
        chart_palette=("38BDF8", "818CF8", "34D399", "FBBF24", "F472B6", "2DD4BF"),
        is_dark=True,
    ),
    "forest": DeckTheme(
        name="forest",
        cover_bg="062C26",
        cover_panel="0B3F36",
        cover_sub="CCFBF1",
        cover_meta="99F6E4",
        bg="FFFFFF",
        surface="F8FAF9",
        border="DCE7E3",
        accent="047857",
        accent_soft="ECFDF5",
        title="062C26",
        text="1E293B",
        muted="5F716C",
        footer="94A3B8",
        table_hdr_bg="062C26",
        table_hdr_fg="FFFFFF",
        table_zebra="F4F9F7",
        table_total_bg="ECFDF5",
        positive="059669",
        negative="DC2626",
        warning="D97706",
        chart_palette=("047857", "0F172A", "0891B2", "D97706", "2563EB", "65A30D"),
        is_dark=False,
    ),
}


def resolve_theme(name: str | None) -> DeckTheme:
    key = (name or "institutional").strip().lower()
    if key in ("dark", "slate", "obsidian", "midnight"):
        return THEMES["midnight"]
    if key in ("forest", "green", "emerald", "wealth"):
        return THEMES["forest"]
    return THEMES["institutional"]


def _clean(val: Any) -> str:
    return _XML_CTRL_RE.sub("", str(val if val is not None else ""))


def _esc_attr(val: Any) -> str:
    return html_mod.escape(_clean(val), quote=True)


def _esc_text(val: Any) -> str:
    return html_mod.escape(_clean(val), quote=False)


def _tone_color(theme: DeckTheme, tone: str | None) -> str:
    t = (tone or "").strip().lower()
    if t in ("positive", "good", "green", "up", "bullish", "ok", "success"):
        return theme.positive
    if t in ("negative", "bad", "red", "down", "bearish", "risk", "danger", "alert"):
        return theme.negative
    if t in ("warning", "warn", "amber", "caution", "neutral_warn"):
        return theme.warning
    return theme.accent


def _infer_delta_tone(delta: str | None, explicit_tone: str | None) -> str | None:
    if explicit_tone:
        return explicit_tone
    s = (delta or "").strip()
    if not s:
        return None
    if s.startswith(("+", "▲", "↑")):
        return "positive"
    if s.startswith(("-", "−", "▼", "↓")):
        return "negative"
    return None


def _runs_xml(
    text: str,
    *,
    sz: int,
    color: str,
    bold: bool = False,
    bold_color: str | None = None,
    font: str = "Calibri",
    parse_bold: bool = True,
) -> str:
    """Build DrawingML `<a:r>` elements, converting `**lead-in**` spans into bold runs."""
    raw = _clean(text)
    if not raw:
        return (
            f'<a:endParaRPr lang="en-US" sz="{sz}">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{font}"/></a:endParaRPr>'
        )

    def _run(chunk: str, is_b: bool, clr: str) -> str:
        b_attr = ' b="1"' if is_b else ""
        return (
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{sz}"{b_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{clr}"/></a:solidFill>'
            f'<a:latin typeface="{font}"/><a:cs typeface="{font}"/>'
            "</a:rPr>"
            f"<a:t>{_esc_text(chunk)}</a:t>"
            "</a:r>"
        )

    if not parse_bold or "**" not in raw:
        # Also auto-bold crisp `Label: rest` lead-ins when bold_color is set and there's a short prefix <= 42 chars
        if parse_bold and not bold and bold_color and ": " in raw:
            head, rest = raw.split(": ", 1)
            if 2 <= len(head) <= 44 and not head.startswith(("http", "www")):
                return _run(head + ": ", True, bold_color) + _run(rest, False, color)
        return _run(raw, bold, color)

    parts: list[str] = []
    pos = 0
    for m in _BOLD_SPAN_RE.finditer(raw):
        if m.start() > pos:
            parts.append(_run(raw[pos : m.start()], bold, color))
        parts.append(_run(m.group(1), True, bold_color or color))
        pos = m.end()
    if pos < len(raw):
        parts.append(_run(raw[pos:], bold, color))
    return "".join(parts)


class _ShapeSeq:
    def __init__(self, start: int = 2) -> None:
        self._n = start

    def next(self) -> int:
        v = self._n
        self._n += 1
        return v


def _rect_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    fill: str | None = None,
    border: str | None = None,
    border_w: int = 9525,
    rounded: bool = False,
    radius_adj: int = 4500,
) -> str:
    geom = (
        f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {radius_adj}"/></a:avLst></a:prstGeom>'
        if rounded
        else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    )
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    ln_xml = (
        f'<a:ln w="{border_w}"><a:solidFill><a:srgbClr val="{border}"/></a:solidFill></a:ln>'
        if border
        else '<a:ln><a:noFill/></a:ln>'
    )
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f"{geom}{fill_xml}{ln_xml}"
        "</p:spPr>"
        '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p/></p:txBody>'
        "</p:sp>"
    )


def _text_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    paragraphs_xml: list[str],
    *,
    fill: str | None = None,
    border: str | None = None,
    rounded: bool = False,
    radius_adj: int = 4500,
    l_ins: int = 0,
    t_ins: int = 0,
    r_ins: int = 0,
    b_ins: int = 0,
    anchor: str = "t",
) -> str:
    geom = (
        f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {radius_adj}"/></a:avLst></a:prstGeom>'
        if rounded
        else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    )
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    ln_xml = (
        f'<a:ln w="9525"><a:solidFill><a:srgbClr val="{border}"/></a:solidFill></a:ln>'
        if border
        else '<a:ln><a:noFill/></a:ln>'
    )
    body_pr = (
        f'<a:bodyPr wrap="square" lIns="{l_ins}" tIns="{t_ins}" '
        f'rIns="{r_ins}" bIns="{b_ins}" anchor="{anchor}"/>'
    )
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f"{geom}{fill_xml}{ln_xml}"
        "</p:spPr>"
        f'<p:txBody>{body_pr}<a:lstStyle/>{"".join(paragraphs_xml) or "<a:p/>"}</p:txBody>'
        "</p:sp>"
    )


def _para(
    text: str,
    *,
    sz: int,
    color: str,
    bold: bool = False,
    bold_color: str | None = None,
    align: str = "l",
    spc_aft: int = 0,
    spc_bef: int = 0,
    ln_spc_pct: int = 118_000,
    bullet_color: str | None = None,
    parse_bold: bool = True,
) -> str:
    ppr_attrs = f' algn="{align}"'
    if bullet_color:
        ppr_attrs += ' marL="210000" indent="-210000"'
    inner_ppr: list[str] = [f'<a:lnSpc><a:spcPct val="{ln_spc_pct}"/></a:lnSpc>']
    if spc_bef > 0:
        inner_ppr.append(f'<a:spcBef><a:spcPts val="{spc_bef}"/></a:spcBef>')
    if spc_aft > 0:
        inner_ppr.append(f'<a:spcAft><a:spcPts val="{spc_aft}"/></a:spcAft>')
    prefix = ""
    if bullet_color:
        prefix = (
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{max(900, sz - 150)}" b="1" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{bullet_color}"/></a:solidFill>'
            '<a:latin typeface="Calibri"/></a:rPr>'
            "<a:t>▪  </a:t>"
            "</a:r>"
        )
    runs = _runs_xml(
        text,
        sz=sz,
        color=color,
        bold=bold,
        bold_color=bold_color,
        parse_bold=parse_bold,
    )
    return f"<a:p><a:pPr{ppr_attrs}>{''.join(inner_ppr)}</a:pPr>{prefix}{runs}</a:p>"


def _slide_shell(shapes: list[str], *, bg_hex: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld>"
        f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        "<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        + "".join(shapes)
        + "</p:spTree></p:cSld>"
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        "</p:sld>"
    )


def _pic_shape(
    seq: _ShapeSeq,
    name: str,
    rid: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
) -> str:
    return (
        "<p:pic>"
        f'<p:nvPicPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</p:spPr>"
        "</p:pic>"
    )


def _is_numeric_col(rows: list[list[Any]], col_idx: int) -> bool:
    non_empty = [str(r[col_idx]).strip() for r in rows if col_idx < len(r) and str(r[col_idx]).strip() not in ("", "-", "—", "N/A")]
    if not non_empty:
        return False
    hits = sum(1 for v in non_empty if _NUMERIC_CELL_RE.match(v))
    return hits >= max(1, int(len(non_empty) * 0.7))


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
    raw_rows = list(table.get("rows") or [])
    columns = [
        str(c)
        for c in (
            table.get("columns")
            or table.get("headers")
            or table.get("header")
            or table.get("cols")
            or []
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

    # Auto-detect total row if explicitly requested or last row starts with Total/Subtotal
    has_total = bool(table.get("total_row"))
    if not has_total and rows:
        first_last = rows[-1][0].strip().lower()
        if first_last.startswith(("total", "subtotal", "portfolio total", "grand total", "net total")):
            has_total = True

    # Auto-proportional column widths from actual text lengths (clamped for visual balance)
    weights: list[float] = []
    for ci in range(ncols):
        max_len = len(columns[ci])
        for r in rows[:24]:
            max_len = max(max_len, len(r[ci]))
        weights.append(float(max(7, min(32, max_len + 2))))
    w_sum = sum(weights) or 1.0
    col_widths = [int(cx * (w / w_sum)) for w in weights]
    col_widths[-1] += cx - sum(col_widths)
    grid_cols = "".join(f'<a:gridCol w="{w}"/>' for w in col_widths)

    numeric_cols = [_is_numeric_col(rows, ci) for ci in range(ncols)]

    # Auto-scale row height and font size so tables NEVER overflow their allocated height
    nrows = len(rows)
    if nrows <= 6 and ncols <= 6:
        hdr_sz, body_sz = 1150, 1100
        hdr_h, max_row_h = 420_000, 390_000
    elif nrows <= 10 and ncols <= 8:
        hdr_sz, body_sz = 1050, 1000
        hdr_h, max_row_h = 380_000, 340_000
    else:
        hdr_sz, body_sz = 950, 900
        hdr_h, max_row_h = 340_000, 290_000

    avail_for_rows = max(600_000, cy - hdr_h)
    row_h = min(max_row_h, max(210_000, avail_for_rows // max(1, nrows)))
    if row_h < 250_000:
        body_sz = min(body_sz, 850)
        hdr_sz = min(hdr_sz, 900)

    def _cell(
        val: str,
        *,
        align: str,
        fill: str,
        fg: str,
        sz: int,
        bold: bool = False,
        top_border: str | None = None,
        bot_border: str | None = None,
    ) -> str:
        b_attr = ' b="1"' if bold else ""
        ln_t = (
            f'<a:lnT w="12700"><a:solidFill><a:srgbClr val="{top_border}"/></a:solidFill></a:lnT>'
            if top_border
            else '<a:lnT><a:noFill/></a:lnT>'
        )
        ln_b = (
            f'<a:lnB w="9525"><a:solidFill><a:srgbClr val="{bot_border}"/></a:solidFill></a:lnB>'
            if bot_border
            else '<a:lnB><a:noFill/></a:lnB>'
        )
        return (
            "<a:tc>"
            '<a:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>'
            f'<a:p><a:pPr algn="{align}"/>'
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{sz}"{b_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{fg}"/></a:solidFill>'
            '<a:latin typeface="Calibri"/><a:cs typeface="Calibri"/></a:rPr>'
            f"<a:t>{_esc_text(val)}</a:t>"
            "</a:r></a:p></a:txBody>"
            f'<a:tcPr marL="91440" marR="91440" marT="40000" marB="40000" anchor="ctr">'
            '<a:lnL><a:noFill/></a:lnL><a:lnR><a:noFill/></a:lnR>'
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
                bold=True,
                bot_border=theme.accent,
            )
            for ci in range(ncols)
        )
        + "</a:tr>"
    ]
    for ri, row in enumerate(rows):
        is_tot = has_total and ri == nrows - 1
        bg = theme.table_total_bg if is_tot else (theme.table_zebra if ri % 2 == 1 else theme.bg)
        fg = theme.title if is_tot else theme.text
        tr_xml.append(
            f'<a:tr h="{row_h}">'
            + "".join(
                _cell(
                    row[ci],
                    align="r" if numeric_cols[ci] else "l",
                    fill=bg,
                    fg=fg,
                    sz=body_sz,
                    bold=is_tot or (ci == 0 and nrows <= 12),
                    top_border=theme.accent if is_tot else None,
                    bot_border=theme.border,
                )
                for ci in range(ncols)
            )
            + "</a:tr>"
        )

    actual_h = min(cy, hdr_h + nrows * row_h)
    return (
        "<p:graphicFrame>"
        f'<p:nvGraphicFramePr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{actual_h}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_xml)}</a:tbl>'
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )


def shown_decimals(values: list[float], least: int, *, computed: int = 4) -> int:
    """How many decimals show these numbers together without losing digits people act on (0.085, 1.0825).

    A number of up to six digits is taken as given and shown in full; a longer one (1/3) comes from a calculation, and
    `computed` significant digits are enough. Large numbers limit the decimals, so all still fit a spreadsheet column."""
    need, whole = least, 1
    for v in values:
        if not math.isfinite(v):
            continue
        text = f"{v:.6g}"
        if float(text) != float(f"{v:.12g}"):
            text = f"{v:.{computed}g}"
        need = max(need, -int(Decimal(text).as_tuple().exponent))
        whole = max(whole, len(str(int(abs(v)))))
    return max(least, min(need, 9 - whole))


def _fmt_val(v: float, prefix: str = "", suffix: str = "") -> str:
    if abs(v - round(v)) < 1e-6:
        num = f"{round(v):,}"
    elif abs(v) >= 100:
        num = f"{v:,.1f}"
    else:
        num = f"{v:,.{shown_decimals([v], 2)}f}".rstrip("0").rstrip(".")
    return f"{prefix}{num}{suffix}"


_CHART_NUMBER_RE = re.compile(r"(\()?\s*([-−+]?)\s*[$€£¥]?\s*([-−]?)((?:\d[\d,]*)?(?:\.\d+)?)\s*%?\s*(\))?")


def _chart_number(v: Any) -> float | None:
    """A chart's value. None for one that is missing or can't be read: it is left out, never drawn as zero."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, str):
        m = _CHART_NUMBER_RE.fullmatch(v.strip())
        if not m or not m[4] or bool(m[1]) != bool(m[5]):
            return None
        n = float(m[4].replace(",", ""))
        return -n if m[1] or "-" in m[2] + m[3] or "−" in m[2] + m[3] else n
    try:
        n = float(v)
    except (TypeError, ValueError):
        return None
    return n if math.isfinite(n) else None


def _render_chart_png(
    chart: dict[str, Any],
    width_emu: int,
    height_emu: int,
    theme: DeckTheme,
) -> bytes | None:
    """Render a crisp 220-DPI deterministic matplotlib PNG matched to the target slide box aspect ratio."""
    try:
        os.environ.setdefault("MPLCONFIGDIR", "/tmp/conclave-mpl")
        import matplotlib

        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except Exception:  # noqa: BLE001
        return None

    # Here and not at the top: the Office worker's bundle loads this file before the helpers.
    from .sandbox_helpers import waterfall_totals

    marks: list[bool | None] = []  # what the rows of a waterfall say about themselves
    ctype = str(chart.get("type") or "bar").strip().lower().replace("-", "_")
    labels = [str(x) for x in (chart.get("labels") or chart.get("categories") or [])]
    raw_series = list(chart.get("series") or [])
    if not raw_series and chart.get("values"):
        raw_series = [{"name": str(chart.get("series_name") or "Value"), "values": chart["values"]}]
    if not raw_series and isinstance(chart.get("data"), list) and chart["data"]:
        # Also accept Recharts-style [{stage/label/name: ..., val: ...}]
        rows = chart["data"]
        x_key = str(chart.get("xKey") or chart.get("x_key") or "")
        if not x_key and isinstance(rows[0], dict):
            x_key = next((k for k, v in rows[0].items() if isinstance(v, str)), "")
        if x_key:
            labels = [str(r.get(x_key, "")) for r in rows if isinstance(r, dict)]
            marks = [
                None if m is None else bool(m)
                for m in (r.get("isTotal", r.get("is_total")) for r in rows if isinstance(r, dict))
            ]
            dict_rows = [r for r in rows if isinstance(r, dict)]
            num_keys = [  # in any row, as the first may lack a value
                k for k in dict.fromkeys(k for r in dict_rows for k in r)
                if k != x_key and k not in ("isTotal", "is_total")
                and any(isinstance(r.get(k), (int, float)) and not isinstance(r.get(k), bool) for r in dict_rows)
            ]
            raw_series = [{"name": k, "values": [r.get(k) for r in dict_rows]} for k in num_keys]

    if not labels or not raw_series:
        return None

    prefix = str(chart.get("value_prefix") or chart.get("valuePrefix") or "")
    suffix = str(chart.get("value_suffix") or chart.get("valueSuffix") or "")
    ctitle = str(chart.get("title") or "").strip()

    w_in = max(3.6, width_emu / 914_400.0)
    h_in = max(2.2, height_emu / 914_400.0)
    bg_c = f"#{theme.bg}"
    fg_c = f"#{theme.text}"
    muted_c = f"#{theme.muted}"
    grid_c = f"#{theme.border}"
    palette = [f"#{c}" for c in theme.chart_palette]

    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=220)
    try:
        fig.patch.set_facecolor(bg_c)
        ax.set_facecolor(bg_c)
        plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]

        series_clean: list[tuple[str, list[float | None], str]] = []
        for idx, s in enumerate(raw_series):
            if not isinstance(s, dict):
                continue
            vals = [_chart_number(v) for v in (s.get("values") or [])[: len(labels)]]
            vals += [None] * (len(labels) - len(vals))
            clr = str(s.get("color") or "").lstrip("#")
            color_hex = f"#{clr}" if re.fullmatch(r"[0-9A-Fa-f]{6}", clr) else palette[idx % len(palette)]
            series_clean.append((str(s.get("name") or f"Series {idx + 1}"), vals, color_hex))

        every = [v for _, vs, _ in series_clean for v in vs if v is not None]
        if not every:
            return None

        if ctype in ("donut", "pie"):
            _, vals, _ = series_clean[0]
            pos_pairs = [(lbl, max(0.0, v)) for lbl, v in zip(labels, vals) if v is not None and v > 0]
            if not pos_pairs:
                return None
            p_labels, p_vals = zip(*pos_pairs)
            total = sum(p_vals) or 1.0
            colors = [palette[i % len(palette)] for i in range(len(p_vals))]
            wedge_props = {"width": 0.42 if ctype == "donut" else 1.0, "edgecolor": bg_c, "linewidth": 2.2}
            wedges, _ = ax.pie(
                p_vals,
                colors=colors,
                startangle=90,
                counterclock=False,
                wedgeprops=wedge_props,
            )
            legend_labels = [
                f"{lbl}  ({_fmt_val(v, prefix, suffix)} · {v / total * 100:.1f}%)"
                for lbl, v in zip(p_labels, p_vals)
            ]
            ax.legend(
                wedges,
                legend_labels,
                loc="center left",
                bbox_to_anchor=(0.98, 0.5),
                frameon=False,
                fontsize=9.5,
                labelcolor=fg_c,
            )
            if ctype == "donut":
                ax.text(
                    0,
                    0.06,
                    _fmt_val(total, prefix, suffix),
                    ha="center",
                    va="center",
                    fontsize=15,
                    fontweight="bold",
                    color=f"#{theme.title}",
                )
                ax.text(0, -0.14, "Total", ha="center", va="center", fontsize=8.5, color=muted_c)
            ax.set_aspect("equal")
        else:
            x_idx = list(range(len(labels)))
            if ctype in ("horizontal_bar", "hbar"):
                n_s = len(series_clean)
                bar_h = 0.66 / max(1, n_s)
                lo, hi = min(0.0, *every), max(0.0, *every)
                span = (hi - lo) or 1.0
                for si, (sname, vals, clr) in enumerate(series_clean):
                    given = [(i + (si - (n_s - 1) / 2) * bar_h, v) for i, v in enumerate(vals) if v is not None]
                    ax.barh([o for o, _ in given], [v for _, v in given], height=bar_h * 0.9, label=sname, color=clr, zorder=3)
                    for o, v in given:
                        ax.text(
                            v + span * (0.015 if v >= 0 else -0.015),
                            o,
                            _fmt_val(v, prefix, suffix),
                            va="center",
                            ha="left" if v >= 0 else "right",
                            fontsize=8.5,
                            fontweight="bold",
                            color=fg_c,
                        )
                ax.set_yticks(x_idx)
                ax.set_yticklabels([lbl[:26] for lbl in labels], fontsize=9, color=fg_c)
                ax.grid(axis="x", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
                ax.set_ylim(len(labels) - 0.5, -0.5)  # also the rows without a bar, the first on top
                ax.set_xlim(lo - span * 0.22 if lo < 0 else 0, hi + span * 0.22 if hi > 0 or lo == 0 else 0)
                if lo < 0:
                    ax.axvline(0, color=muted_c, linewidth=0.9, zorder=4)
                ax.xaxis.set_visible(False)
            elif ctype == "stacked_bar":
                tops, lows = [0.0] * len(labels), [0.0] * len(labels)
                for sname, given, clr in series_clean:
                    vals = [v or 0.0 for v in given]
                    starts = [t if v >= 0 else low for t, low, v in zip(tops, lows, vals)]
                    at = [i for i in x_idx if given[i] is not None]
                    ax.bar(at, [vals[i] for i in at], width=0.56, bottom=[starts[i] for i in at], label=sname, color=clr, zorder=3)
                    tops = [t + max(v, 0.0) for t, v in zip(tops, vals)]
                    lows = [low + min(v, 0.0) for low, v in zip(lows, vals)]
                if min(lows) < 0:
                    ax.axhline(0, color=muted_c, linewidth=0.9, zorder=4)
                for i, (top, low) in enumerate(zip(tops, lows)):
                    if all(vs[i] is None for _, vs, _ in series_clean):
                        continue
                    tot = top + low
                    ax.text(
                        i,
                        top + (max(tops or [1]) * 0.02),
                        _fmt_val(tot, prefix, suffix),
                        ha="center",
                        va="bottom",
                        fontsize=8.5,
                        fontweight="bold",
                        color=fg_c,
                    )
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:16] for lbl in labels], fontsize=9, color=fg_c, rotation=18 if len(labels) > 6 else 0)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
                ax.set_xlim(-0.6, len(labels) - 0.4)
                ax.set_ylim(min(lows or [0.0]) * 1.18, (max(tops or [1.0]) or -min(lows) * 0.15 or 1.0) * 1.18)
            elif ctype == "waterfall":
                _, steps, _ = series_clean[0]
                vals = [v or 0.0 for v in steps]  # a missing step has no bar and changes nothing
                n_v = len(vals)
                given = chart.get("totals")
                if isinstance(given, list):
                    totals = {i + n_v if i < 0 else i for i in given if isinstance(i, int) and -n_v <= i < n_v}
                else:
                    totals = waterfall_totals(labels, vals, marks)
                running = 0.0
                for i, v in enumerate(vals):
                    if steps[i] is None:
                        continue
                    if i in totals:
                        bot, h = 0.0, v
                        clr = palette[0] if i == 0 else f"#{theme.table_hdr_bg}"
                        running = v
                    else:
                        bot = running if v >= 0 else running + v
                        h = abs(v)
                        clr = f"#{theme.positive}" if v >= 0 else f"#{theme.negative}"
                        running += v
                    ax.bar(i, h, bottom=bot, width=0.56, color=clr, zorder=3)
                    top_y = bot + h
                    lbl_s = ("+" if v > 0 and i not in totals else "") + _fmt_val(v, prefix, suffix)
                    ax.text(i, top_y + (max(abs(x) for x in vals) or 1.0) * 0.02, lbl_s, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=fg_c)
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:15] for lbl in labels], fontsize=9, color=fg_c)
                ax.set_xlim(-0.6, len(labels) - 0.4)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
            elif ctype in ("line", "area"):
                for sname, given, clr in series_clean:
                    vals = [math.nan if v is None else v for v in given]  # a gap in the line
                    ax.plot(x_idx, vals, marker="o", linewidth=2.4, markersize=5.5, label=sname, color=clr, zorder=4)
                    if ctype == "area":
                        ax.fill_between(x_idx, vals, alpha=0.14, color=clr, zorder=2)
                    if len(series_clean) <= 2 and len(labels) <= 8:
                        for i, v in enumerate(given):
                            if v is None:
                                continue
                            ax.text(i, v, f" {_fmt_val(v, prefix, suffix)}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=fg_c)
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:15] for lbl in labels], fontsize=9, color=fg_c)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
            else:
                # bar / grouped_bar / column
                n_s = len(series_clean)
                bar_w = 0.66 / max(1, n_s)
                max_v, min_v = max(every), min(every)
                span = max(1.0, max_v - min(0.0, min_v))
                for si, (sname, vals, clr) in enumerate(series_clean):
                    given = [(i + (si - (n_s - 1) / 2) * bar_w, v) for i, v in enumerate(vals) if v is not None]
                    ax.bar([o for o, _ in given], [v for _, v in given], width=bar_w * 0.9, label=sname, color=clr, zorder=3)
                    if len(labels) * n_s <= 14:
                        for o, v in given:
                            y_pos = v + span * 0.02 if v >= 0 else v - span * 0.04
                            ax.text(
                                o,
                                y_pos,
                                _fmt_val(v, prefix, suffix),
                                ha="center",
                                va="bottom" if v >= 0 else "top",
                                fontsize=8,
                                fontweight="bold",
                                color=fg_c,
                            )
                ax.set_xticks(x_idx)
                ax.set_xticklabels([lbl[:16] for lbl in labels], fontsize=9, color=fg_c, rotation=18 if len(labels) > 6 else 0)
                ax.grid(axis="y", linestyle="--", linewidth=0.7, color=grid_c, zorder=0)
                ax.set_xlim(-0.6, len(labels) - 0.4)
                ax.set_ylim(min(0.0, min_v * 1.18), max_v * 1.18 if max_v > 0 else (1.0 if min_v >= 0 else span * 0.06))

            for spine in ("top", "right"):
                ax.spines[spine].set_visible(False)
            for spine in ("left", "bottom"):
                ax.spines[spine].set_color(grid_c)
                ax.spines[spine].set_linewidth(0.8)
            ax.tick_params(colors=muted_c, labelsize=8.5, length=0)
            if len(series_clean) > 1:
                ax.legend(
                    loc="lower left",
                    bbox_to_anchor=(-0.01, 1.02),
                    ncol=min(4, len(series_clean)),
                    frameon=False,
                    fontsize=9,
                    labelcolor=fg_c,
                    borderaxespad=0.0,
                )

        if ctitle:
            if ctype in ("donut", "pie"):
                fig.suptitle(
                    ctitle,
                    x=0.04,
                    y=0.96,
                    ha="left",
                    fontsize=11.5,
                    fontweight="bold",
                    color=f"#{theme.title}",
                )
            else:
                ax.set_title(
                    ctitle,
                    fontsize=11.5,
                    fontweight="bold",
                    color=f"#{theme.title}",
                    loc="left",
                    pad=30 if len(series_clean) > 1 else 12,
                )

        if ctitle and ctype in ("donut", "pie"):
            fig.tight_layout(pad=0.6, rect=[0.0, 0.0, 1.0, 0.90])
        else:
            fig.tight_layout(pad=0.6)
        buf = io.BytesIO()
        # Deterministic PNG output without Software/timestamp metadata so SHA-256 approvals match across retries.
        fig.savefig(buf, format="png", dpi=220, facecolor=bg_c, metadata={"Software": ""})
        return buf.getvalue()
    except Exception:  # noqa: BLE001
        return None
    finally:
        plt.close(fig)


def _normalize_section(raw: dict[str, Any]) -> dict[str, Any]:
    """Forgivingly normalize common LLM section schemas so decks never fall back to blank 'Analysis / No items.'"""
    if not isinstance(raw, dict):
        return {"heading": "Overview", "bullets": [str(raw)]}

    heading = str(
        raw.get("heading")
        or raw.get("title")
        or raw.get("slide_title")
        or raw.get("name")
        or ""
    ).strip()
    subtitle = str(raw.get("subtitle") or raw.get("takeaway") or raw.get("subhead") or "").strip()
    kicker = str(raw.get("kicker") or raw.get("category") or raw.get("eyebrow") or raw.get("tag") or "").strip()
    layout = str(raw.get("layout") or "").strip().lower()
    text = str(raw.get("text") or raw.get("body") or raw.get("summary") or raw.get("paragraph") or "").strip()
    notes = str(raw.get("notes") or raw.get("speaker_notes") or "").strip() or None

    raw_bullets = raw.get("bullets") or raw.get("points") or raw.get("items") or raw.get("highlights")
    bullets: list[str] = []
    if isinstance(raw_bullets, list):
        bullets = [str(b).strip() for b in raw_bullets if str(b).strip()]
    elif isinstance(raw_bullets, str) and raw_bullets.strip():
        bullets = [ln.lstrip("•-* ").strip() for ln in raw_bullets.splitlines() if ln.strip()]

    metrics: list[dict[str, Any]] = []
    raw_metrics = raw.get("metrics") or raw.get("kpis") or raw.get("stats")
    if isinstance(raw_metrics, list):
        metrics = [m for m in raw_metrics if isinstance(m, dict) and (m.get("value") is not None or m.get("label"))]

    columns: list[dict[str, Any]] = []
    raw_cols = raw.get("columns") or raw.get("panels")
    if isinstance(raw_cols, list):
        columns = [c for c in raw_cols if isinstance(c, dict)]

    # Disambiguate `cards` or `content` gracefully
    raw_cards = raw.get("cards")
    if isinstance(raw_cards, list) and raw_cards:
        if all(isinstance(c, dict) and c.get("value") is not None for c in raw_cards):
            metrics = metrics or raw_cards
        elif all(isinstance(c, dict) for c in raw_cards):
            columns = columns or raw_cards

    raw_content = raw.get("content")
    if raw_content is not None and not (bullets or text or metrics or columns):
        if isinstance(raw_content, str) and raw_content.strip():
            text = raw_content.strip()
        elif isinstance(raw_content, list) and raw_content:
            if all(isinstance(x, str) for x in raw_content):
                bullets = [x.strip() for x in raw_content if x.strip()]
            elif all(isinstance(x, dict) and x.get("value") is not None for x in raw_content):
                metrics = raw_content
            elif all(isinstance(x, dict) for x in raw_content):
                columns = raw_content

    table = raw.get("table") if isinstance(raw.get("table"), dict) else None
    chart = raw.get("chart") if isinstance(raw.get("chart"), dict) else None
    callout = raw.get("callout")

    return {
        "heading": heading or ("Section" if layout == "section" else "Key Highlights"),
        "subtitle": subtitle,
        "kicker": kicker,
        "layout": layout,
        "text": text,
        "bullets": bullets,
        "metrics": metrics,
        "columns": columns,
        "table": table,
        "chart": chart,
        "callout": callout,
        "notes": notes,
    }


def _render_kpi_strip(
    seq: _ShapeSeq,
    metrics: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
) -> list[str]:
    cards = metrics[:4]
    if not cards:
        return []
    gap = 180_000
    n = len(cards)
    card_w = (w - gap * (n - 1)) // n
    shapes: list[str] = []
    for i, m in enumerate(cards):
        cx = x + i * (card_w + gap)
        lbl = str(m.get("label") or m.get("title") or m.get("name") or "Metric").upper()
        val = str(m.get("value") if m.get("value") is not None else "—")
        delta = str(m.get("delta") or m.get("change") or m.get("subtext") or m.get("detail") or "").strip()
        tone = _infer_delta_tone(delta, m.get("tone"))
        bar_clr = _tone_color(theme, tone)
        # Card background + subtle border + crisp top accent bar
        shapes.append(_rect_shape(seq, f"KpiCard_{i}", cx, y, card_w, h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=5500))
        shapes.append(_rect_shape(seq, f"KpiBar_{i}", cx + 110_000, y, card_w - 220_000, 42_000, fill=bar_clr))
        # Auto-size big number so long strings never awkwardly wrap
        val_sz = 2600 if len(val) <= 9 else (2200 if len(val) <= 13 else 1800)
        paras = [
            _para(lbl, sz=900, color=theme.muted, bold=True, spc_aft=600, parse_bold=False),
            _para(val, sz=val_sz, color=theme.title, bold=True, spc_aft=400 if delta else 0, parse_bold=False),
        ]
        if delta:
            d_clr = _tone_color(theme, tone) if tone else theme.muted
            paras.append(_para(delta, sz=1000, color=d_clr, bold=bool(tone), parse_bold=False))
        shapes.append(
            _text_shape(
                seq,
                f"KpiText_{i}",
                cx,
                y + 42_000,
                card_w,
                h - 42_000,
                paras,
                l_ins=140_000,
                r_ins=120_000,
                t_ins=90_000,
                b_ins=90_000,
                anchor="ctr",
            )
        )
    return shapes


def _render_column_cards(
    seq: _ShapeSeq,
    columns: list[dict[str, Any]],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
) -> list[str]:
    cols = columns[:3]
    if not cols:
        return []
    gap = 200_000
    n = len(cols)
    col_w = (w - gap * (n - 1)) // n
    shapes: list[str] = []
    for i, col in enumerate(cols):
        cx = x + i * (col_w + gap)
        hdr = str(col.get("heading") or col.get("title") or col.get("name") or f"Column {i + 1}").strip()
        tone_clr = _tone_color(theme, col.get("tone")) if col.get("tone") else (theme.accent if i == 0 else theme.chart_palette[i % len(theme.chart_palette)])
        body_txt = str(col.get("text") or col.get("body") or col.get("summary") or "").strip()
        raw_b = col.get("bullets") or col.get("items") or col.get("points") or []
        bullets = [str(b).strip() for b in raw_b if str(b).strip()] if isinstance(raw_b, list) else []

        shapes.append(_rect_shape(seq, f"ColCard_{i}", cx, y, col_w, h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4000))
        shapes.append(_rect_shape(seq, f"ColAccent_{i}", cx + 95_000, y, col_w - 190_000, 46_000, fill=tone_clr))

        paras: list[str] = [
            _para(hdr, sz=1400, color=theme.title, bold=True, spc_aft=900, parse_bold=False),
        ]
        if body_txt:
            paras.append(_para(body_txt, sz=1200, color=theme.text, bold_color=theme.title, spc_aft=800, ln_spc_pct=122_000))
        b_sz = 1200 if len(bullets) <= 5 else (1100 if len(bullets) <= 7 else 1000)
        for b in bullets:
            paras.append(_para(b, sz=b_sz, color=theme.text, bold_color=theme.title, spc_aft=650, ln_spc_pct=118_000, bullet_color=tone_clr))
        shapes.append(
            _text_shape(
                seq,
                f"ColBody_{i}",
                cx,
                y + 48_000,
                col_w,
                h - 48_000,
                paras,
                l_ins=170_000,
                r_ins=160_000,
                t_ins=140_000,
                b_ins=120_000,
                anchor="t",
            )
        )
    return shapes


def _render_callout(
    seq: _ShapeSeq,
    callout: Any,
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
) -> list[str]:
    if isinstance(callout, dict):
        title = str(callout.get("title") or callout.get("label") or "").strip()
        text = str(callout.get("text") or callout.get("body") or "").strip()
        tone_clr = _tone_color(theme, callout.get("tone"))
    else:
        title, text, tone_clr = "Key Takeaway", str(callout).strip(), theme.accent
    if not text:
        return []
    line = f"**{title}:** {text}" if title else text
    return [
        _rect_shape(seq, "CalloutBg", x, y, w, h, fill=theme.accent_soft, border=theme.border, rounded=True, radius_adj=5000),
        _rect_shape(seq, "CalloutStripe", x + 32_000, y + 72_000, 48_000, h - 144_000, fill=tone_clr),
        _text_shape(
            seq,
            "CalloutText",
            x + 92_000,
            y,
            w - 92_000,
            h,
            [_para(line, sz=1150, color=theme.text, bold_color=theme.title, ln_spc_pct=115_000)],
            l_ins=110_000,
            r_ins=140_000,
            t_ins=60_000,
            b_ins=60_000,
            anchor="ctr",
        ),
    ]


def _render_vector_fallback_chart(
    seq: _ShapeSeq,
    chart: dict[str, Any],
    x: int,
    y: int,
    w: int,
    h: int,
    theme: DeckTheme,
) -> list[str]:
    """Pure DrawingML horizontal bar chart fallback when matplotlib is unavailable."""
    labels = [str(v) for v in (chart.get("labels") or [])][:8]
    raw_s = list(chart.get("series") or [])
    vals = [_chart_number(v) for v in (raw_s[0].get("values") or [])[: len(labels)]] if raw_s else []
    given = [v for v in vals if v is not None]
    if not labels or not given:
        return []
    prefix = str(chart.get("value_prefix") or "")
    suffix = str(chart.get("value_suffix") or "")
    lo, hi = min(0.0, *given), max(0.0, *given)
    span = (hi - lo) or 1.0
    shapes = [_rect_shape(seq, "ChartCard", x, y, w, h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=3500)]
    cur_y = y + 140_000
    ctitle = str(chart.get("title") or "").strip()
    if ctitle:
        shapes.append(_text_shape(seq, "ChartTitle", x + 160_000, cur_y, w - 320_000, 300_000, [_para(ctitle, sz=1300, color=theme.title, bold=True, parse_bold=False)]))
        cur_y += 340_000
    row_h = max(280_000, min(480_000, (y + h - 140_000 - cur_y) // len(labels)))
    lbl_w = int(w * 0.28)
    bar_max_w = int(w * 0.52)
    for i, (lbl, v) in enumerate(zip(labels, vals)):
        ry = cur_y + i * row_h
        shapes.append(_text_shape(seq, f"BarLbl_{i}", x + 140_000, ry, lbl_w, row_h, [_para(lbl[:24], sz=1050, color=theme.text, align="r", parse_bold=False)], anchor="ctr"))
        if v is None:
            continue
        bw = max(60_000, int(bar_max_w * (abs(v) / span)))
        zero = x + 180_000 + lbl_w + int(bar_max_w * (-lo / span))
        left = max(x + 180_000 + lbl_w, zero - bw) if v < 0 else zero
        shapes.append(_rect_shape(seq, f"Bar_{i}", left, ry + int(row_h * 0.2), bw, int(row_h * 0.6), fill=theme.chart_palette[i % len(theme.chart_palette)], rounded=True, radius_adj=12000))
        shapes.append(_text_shape(seq, f"BarVal_{i}", max(zero, left + bw) + 40_000, ry, 950_000, row_h, [_para(_fmt_val(v, prefix, suffix), sz=1050, color=theme.title, bold=True, parse_bold=False)], anchor="ctr"))
    return shapes


def build_cover_slide(
    *,
    title: str,
    subtitle: str,
    date_label: str,
    watermark: str,
    theme: DeckTheme,
    kicker: str = "EXECUTIVE PRESENTATION",
) -> str:
    seq = _ShapeSeq()
    right_w = 3_400_000
    right_x = SLIDE_W - right_w
    shapes: list[str] = [
        # Right geometric panel + crisp vertical accent stripe + subtle secondary accent accent block
        _rect_shape(seq, "CoverPanel", right_x, 0, right_w, SLIDE_H, fill=theme.cover_panel),
        _rect_shape(seq, "CoverAccentStripe", right_x, 0, 72_000, SLIDE_H, fill=theme.accent),
        _rect_shape(seq, "CoverAccentCorner", SLIDE_W - 1_200_000, SLIDE_H - 1_200_000, 1_200_000, 1_200_000, fill=theme.accent),
        _rect_shape(seq, "CoverAccentMask", SLIDE_W - 1_120_000, SLIDE_H - 1_120_000, 1_120_000, 1_120_000, fill=theme.cover_panel),
        # Top-left uppercase kicker
        _text_shape(
            seq,
            "CoverKicker",
            MARGIN_X + 120_000,
            1_280_000,
            7_400_000,
            300_000,
            [_para(kicker.upper(), sz=1050, color=theme.accent, bold=True, parse_bold=False)],
        ),
        # Main Title
        _text_shape(
            seq,
            "CoverTitle",
            MARGIN_X + 120_000,
            1_680_000,
            7_600_000,
            1_950_000,
            [_para(title, sz=3800 if len(title) <= 44 else 3200, color="FFFFFF", bold=True, ln_spc_pct=112_000, parse_bold=False)],
            anchor="t",
        ),
        # Short accent rule
        _rect_shape(seq, "CoverRule", MARGIN_X + 120_000, 3_760_000, 1_100_000, 48_000, fill=theme.accent),
        # Subtitle
        _text_shape(
            seq,
            "CoverSubtitle",
            MARGIN_X + 120_000,
            3_980_000,
            7_400_000,
            1_050_000,
            [_para(subtitle or "Investment Committee Briefing", sz=1600, color=theme.cover_sub, ln_spc_pct=128_000, parse_bold=False)],
        ),
        # Clean metadata footer
        _text_shape(
            seq,
            "CoverMeta",
            MARGIN_X + 120_000,
            5_820_000,
            7_600_000,
            600_000,
            [
                _para(date_label, sz=1100, color=theme.cover_sub, bold=True, spc_aft=250, parse_bold=False),
                _para(watermark, sz=850, color=theme.cover_meta, parse_bold=False),
            ],
        ),
    ]
    return _slide_shell(shapes, bg_hex=theme.cover_bg)


def build_section_divider_slide(
    *,
    section_num: int,
    heading: str,
    subtitle: str,
    watermark: str,
    theme: DeckTheme,
) -> str:
    seq = _ShapeSeq()
    shapes = [
        _rect_shape(seq, "SecLeftStripe", 0, 0, 140_000, SLIDE_H, fill=theme.accent),
        _text_shape(
            seq,
            "SecNum",
            MARGIN_X + 200_000,
            1_850_000,
            2_000_000,
            700_000,
            [_para(f"{section_num:02d}", sz=4400, color=theme.accent, bold=True, parse_bold=False)],
        ),
        _text_shape(
            seq,
            "SecTitle",
            MARGIN_X + 200_000,
            2_650_000,
            9_600_000,
            1_300_000,
            [_para(heading, sz=3400, color="FFFFFF", bold=True, ln_spc_pct=112_000, parse_bold=False)],
        ),
        _rect_shape(seq, "SecRule", MARGIN_X + 200_000, 4_060_000, 1_100_000, 44_000, fill=theme.accent),
    ]
    if subtitle:
        shapes.append(
            _text_shape(
                seq,
                "SecSub",
                MARGIN_X + 200_000,
                4_280_000,
                9_200_000,
                900_000,
                [_para(subtitle, sz=1500, color=theme.cover_sub, ln_spc_pct=125_000, parse_bold=False)],
            )
        )
    if watermark:
        shapes.append(
            _text_shape(
                seq,
                "SecFooter",
                MARGIN_X + 200_000,
                6_200_000,
                9_000_000,
                320_000,
                [_para(watermark, sz=850, color=theme.cover_meta, parse_bold=False)],
            )
        )
    return _slide_shell(shapes, bg_hex=theme.cover_bg)


def build_modern_content_slide(
    *,
    section: dict[str, Any],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
) -> tuple[str, list[tuple[str, str]]]:
    """Build one 16:9 content slide, returning (slide_xml, [(rel_id, media_rel_target), ...])."""
    sec = _normalize_section(section)
    seq = _ShapeSeq()
    extra_rels: list[tuple[str, str]] = []

    shapes: list[str] = [
        # Sleek 4pt top accent bar
        _rect_shape(seq, "TopAccent", 0, 0, SLIDE_W, 54_000, fill=theme.accent),
    ]

    # Header zone
    has_kicker = bool(sec["kicker"])
    has_sub = bool(sec["subtitle"])
    if has_kicker:
        shapes.append(
            _text_shape(
                seq,
                "Kicker",
                MARGIN_X,
                165_000,
                CONTENT_W,
                210_000,
                [_para(sec["kicker"].upper(), sz=950, color=theme.accent, bold=True, parse_bold=False)],
            )
        )
    title_y = 355_000 if has_kicker else 235_000
    title_h = 440_000 if has_sub else 580_000
    title_sz = 2300 if len(sec["heading"]) <= 58 else 2000
    shapes.append(
        _text_shape(
            seq,
            "SlideTitle",
            MARGIN_X,
            title_y,
            CONTENT_W,
            title_h,
            [_para(sec["heading"], sz=title_sz, color=theme.title, bold=True, parse_bold=False)],
            anchor="ctr" if not has_sub else "t",
        )
    )
    if has_sub:
        shapes.append(
            _text_shape(
                seq,
                "SlideSubtitle",
                MARGIN_X,
                795_000,
                CONTENT_W,
                310_000,
                [_para(sec["subtitle"], sz=1200, color=theme.muted, parse_bold=False)],
                anchor="t",
            )
        )
    shapes.append(_rect_shape(seq, "HeaderRule", MARGIN_X, HEADER_RULE_Y, CONTENT_W, 12_700, fill=theme.border))

    # Reserve bottom callout height if present
    cur_y = BODY_TOP
    end_y = BODY_BOT
    callout_h = 0
    if sec["callout"]:
        callout_h = 660_000
        end_y -= callout_h + 150_000

    metrics = sec["metrics"]
    columns = sec["columns"]
    table = sec["table"]
    chart = sec["chart"]
    bullets = sec["bullets"]
    text = sec["text"]

    has_main_body = bool(columns or table or chart or bullets or text)

    # 1. KPI strip (or full KPI grid if no other body)
    if metrics:
        if not has_main_body and len(metrics) > 4:
            # 2-row KPI showcase
            half = (len(metrics) + 1) // 2
            row_h = (end_y - cur_y - 220_000) // 2
            shapes.extend(_render_kpi_strip(seq, metrics[:half], MARGIN_X, cur_y, CONTENT_W, row_h, theme))
            shapes.extend(_render_kpi_strip(seq, metrics[half:], MARGIN_X, cur_y + row_h + 220_000, CONTENT_W, row_h, theme))
            cur_y = end_y
        elif not has_main_body:
            kpi_h = min(2_150_000, end_y - cur_y)
            top_pad = max(0, ((end_y - cur_y) - kpi_h) // 2)
            shapes.extend(_render_kpi_strip(seq, metrics, MARGIN_X, cur_y + top_pad, CONTENT_W, kpi_h, theme))
            cur_y = end_y
        else:
            kpi_h = 1_260_000
            shapes.extend(_render_kpi_strip(seq, metrics, MARGIN_X, cur_y, CONTENT_W, kpi_h, theme))
            cur_y += kpi_h + 200_000

    avail_h = max(900_000, end_y - cur_y)

    # 2. Main body layout
    if chart:
        has_side_text = bool(bullets or text or table)
        if has_side_text:
            chart_w = int(CONTENT_W * 0.58)
            gap = 220_000
            side_x = MARGIN_X + chart_w + gap
            side_w = CONTENT_W - chart_w - gap
        else:
            chart_w = CONTENT_W
            side_x, side_w = 0, 0

        png_bytes = _render_chart_png(chart, chart_w, avail_h, theme)
        if png_bytes:
            media_counter[0] += 1
            media_name = f"chart{media_counter[0]}.png"
            media_out.append((f"ppt/media/{media_name}", png_bytes))
            rid = f"rId{10 + len(extra_rels)}"
            extra_rels.append((rid, f"../media/{media_name}"))
            shapes.append(_rect_shape(seq, "ChartFrame", MARGIN_X, cur_y, chart_w, avail_h, fill=theme.bg, border=theme.border, rounded=True, radius_adj=3000))
            shapes.append(_pic_shape(seq, "ChartImg", rid, MARGIN_X + 60_000, cur_y + 60_000, chart_w - 120_000, avail_h - 120_000))
        else:
            shapes.extend(_render_vector_fallback_chart(seq, chart, MARGIN_X, cur_y, chart_w, avail_h, theme))

        if has_side_text:
            if table:
                shapes.append(_table_shape(seq, "SideTable", side_x, cur_y, side_w, avail_h, table, theme))
            else:
                side_paras: list[str] = [_para("Key Takeaways", sz=1350, color=theme.title, bold=True, spc_aft=800, parse_bold=False)]
                if text:
                    side_paras.append(_para(text, sz=1150, color=theme.text, bold_color=theme.title, spc_aft=700, ln_spc_pct=122_000))
                b_sz = 1150 if len(bullets) <= 5 else 1050
                for b in bullets:
                    side_paras.append(_para(b, sz=b_sz, color=theme.text, bold_color=theme.title, spc_aft=650, ln_spc_pct=118_000, bullet_color=theme.accent))
                shapes.append(_rect_shape(seq, "SideCard", side_x, cur_y, side_w, avail_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4000))
                shapes.append(_rect_shape(seq, "SideBar", side_x + 95_000, cur_y, side_w - 190_000, 46_000, fill=theme.accent))
                shapes.append(
                    _text_shape(
                        seq,
                        "SideBody",
                        side_x,
                        cur_y + 46_000,
                        side_w,
                        avail_h - 46_000,
                        side_paras,
                        l_ins=160_000,
                        r_ins=150_000,
                        t_ins=140_000,
                        b_ins=120_000,
                    )
                )
    elif table:
        if bullets or text:
            # Split cleanly: table on left 62%, commentary card on right 35%
            tbl_w = int(CONTENT_W * 0.62)
            gap = 220_000
            side_x = MARGIN_X + tbl_w + gap
            side_w = CONTENT_W - tbl_w - gap
            shapes.append(_table_shape(seq, "DataTable", MARGIN_X, cur_y, tbl_w, avail_h, table, theme))
            side_paras = [_para("Highlights", sz=1350, color=theme.title, bold=True, spc_aft=800, parse_bold=False)]
            if text:
                side_paras.append(_para(text, sz=1150, color=theme.text, bold_color=theme.title, spc_aft=700))
            for b in bullets:
                side_paras.append(_para(b, sz=1150 if len(bullets) <= 5 else 1050, color=theme.text, bold_color=theme.title, spc_aft=650, bullet_color=theme.accent))
            shapes.append(_rect_shape(seq, "TblSideCard", side_x, cur_y, side_w, avail_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=4000))
            shapes.append(_rect_shape(seq, "TblSideBar", side_x + 95_000, cur_y, side_w - 190_000, 46_000, fill=theme.accent))
            shapes.append(_text_shape(seq, "TblSideText", side_x, cur_y + 46_000, side_w, avail_h - 46_000, side_paras, l_ins=160_000, r_ins=150_000, t_ins=140_000, b_ins=120_000))
        else:
            fn = str(table.get("footnote") or "").strip()
            t_h = avail_h - (280_000 if fn else 0)
            shapes.append(_table_shape(seq, "DataTable", MARGIN_X, cur_y, CONTENT_W, t_h, table, theme))
            if fn:
                shapes.append(_text_shape(seq, "TableFootnote", MARGIN_X, cur_y + t_h + 40_000, CONTENT_W, 240_000, [_para(fn, sz=900, color=theme.muted, parse_bold=False)]))
    elif columns:
        shapes.extend(_render_column_cards(seq, columns, MARGIN_X, cur_y, CONTENT_W, avail_h, theme))
    elif len(bullets) >= 6 and not text:
        # Auto-split dense 6+ bullet lists into 2 clean balanced cards instead of a cramped wall of text!
        mid = (len(bullets) + 1) // 2
        auto_cols = [
            {"heading": "Key Points", "bullets": bullets[:mid]},
            {"heading": "Additional Detail", "bullets": bullets[mid:]},
        ]
        shapes.extend(_render_column_cards(seq, auto_cols, MARGIN_X, cur_y, CONTENT_W, avail_h, theme))
    elif bullets or text:
        paras: list[str] = []
        if text:
            paras.append(_para(text, sz=1400, color=theme.text, bold_color=theme.title, spc_aft=1000, ln_spc_pct=128_000))
        b_sz = 1400 if len(bullets) <= 4 else (1300 if len(bullets) <= 6 else 1150)
        for b in bullets:
            paras.append(_para(b, sz=b_sz, color=theme.text, bold_color=theme.title, spc_aft=850, ln_spc_pct=122_000, bullet_color=theme.accent))
        shapes.append(_rect_shape(seq, "ContentCard", MARGIN_X, cur_y, CONTENT_W, avail_h, fill=theme.surface, border=theme.border, rounded=True, radius_adj=3200))
        shapes.append(
            _text_shape(
                seq,
                "ContentBody",
                MARGIN_X,
                cur_y,
                CONTENT_W,
                avail_h,
                paras,
                l_ins=240_000,
                r_ins=240_000,
                t_ins=200_000,
                b_ins=180_000,
                anchor="t",
            )
        )

    # 3. Bottom Callout banner if present
    if sec["callout"] and callout_h > 0:
        shapes.extend(_render_callout(seq, sec["callout"], MARGIN_X, end_y + 150_000, CONTENT_W, callout_h, theme))

    # 4. Crisp subtle footer + slide number
    shapes.append(_rect_shape(seq, "FooterRule", MARGIN_X, FOOTER_RULE_Y, CONTENT_W, 9_525, fill=theme.border))
    left_footer = f"{deck_title}  ·  {watermark}" if watermark else deck_title
    shapes.append(
        _text_shape(
            seq,
            "FooterLeft",
            MARGIN_X,
            FOOTER_TEXT_Y,
            CONTENT_W - 1_500_000,
            260_000,
            [_para(left_footer[:130], sz=850, color=theme.footer, parse_bold=False)],
            anchor="ctr",
        )
    )
    if total_slides > 0:
        shapes.append(
            _text_shape(
                seq,
                "FooterPage",
                SLIDE_W - MARGIN_X - 1_400_000,
                FOOTER_TEXT_Y,
                1_400_000,
                260_000,
                [_para(f"{slide_num} / {total_slides}", sz=850, color=theme.muted, bold=True, align="r", parse_bold=False)],
                anchor="ctr",
            )
        )

    return _slide_shell(shapes, bg_hex=theme.bg), extra_rels


def build_provenance_appendix_slide(
    *,
    space_id: str,
    epoch: int,
    task_id: str,
    root_task_id: str,
    generated_at: str,
    sources: list[str],
    deck_title: str,
    slide_num: int,
    total_slides: int,
    watermark: str,
    theme: DeckTheme,
) -> str:
    sec = {
        "kicker": "GOVERNANCE & AUDIT",
        "heading": "Data Provenance & Verification",
        "subtitle": "Generated inside Conclave's isolated compliance sandbox with deterministic verification.",
        "columns": [
            {
                "heading": "Execution Envelope",
                "bullets": [
                    f"**Space:** {space_id} (Epoch {epoch})",
                    f"**Task ID:** {task_id}",
                    f"**Root Task:** {root_task_id}",
                    f"**Generated (UTC):** {generated_at}",
                    "**Processor:** Extend-HQ extend-slides",
                ],
            },
            {
                "heading": "Verified Sources",
                "bullets": [str(s) for s in (sources or ["Workspace-derived analysis"])[:10]],
            },
        ],
    }
    xml, _ = build_modern_content_slide(
        section=sec,
        deck_title=deck_title,
        slide_num=slide_num,
        total_slides=total_slides,
        watermark=watermark,
        theme=theme,
        media_out=[],
        media_counter=[0],
    )
    return xml
