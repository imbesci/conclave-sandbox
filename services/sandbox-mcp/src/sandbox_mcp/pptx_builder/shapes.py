from __future__ import annotations

from sandbox_mcp.pptx_builder.colors import _color_xml
from sandbox_mcp.pptx_builder.measures import _BOLD_SPAN_RE
from sandbox_mcp.pptx_builder.text_runs import _runs_xml
from sandbox_mcp.pptx_builder.text_xml import _clean, _esc_attr, _esc_text
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.layouts import PlaceholderSpec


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
    fill_scheme: str | None = None,
    border: str | None = None,
    border_w: int = 9525,
    rounded: bool = False,
    radius_adj: int = 4500,
    theme: DeckTheme | None = None,
) -> str:
    geom = (
        f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {radius_adj}"/></a:avLst></a:prstGeom>'
        if rounded
        else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    )
    fill_xml = (
        f"<a:solidFill>{_color_xml(fill, scheme_slot=fill_scheme, theme=theme)}</a:solidFill>"
        if fill
        else "<a:noFill/>"
    )
    ln_xml = (
        f'<a:ln w="{border_w}"><a:solidFill>{_color_xml(border)}</a:solidFill></a:ln>'
        if border
        else "<a:ln><a:noFill/></a:ln>"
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


def _ellipse_shape(
    seq: _ShapeSeq,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    fill: str | None = None,
    fill_scheme: str | None = None,
    border: str | None = None,
    border_w: int = 12_700,
    paragraphs_xml: list[str] | None = None,
    theme: DeckTheme | None = None,
) -> str:
    fill_xml = (
        f"<a:solidFill>{_color_xml(fill, scheme_slot=fill_scheme, theme=theme)}</a:solidFill>"
        if fill
        else "<a:noFill/>"
    )
    ln_xml = (
        f'<a:ln w="{border_w}"><a:solidFill>{_color_xml(border)}</a:solidFill></a:ln>'
        if border
        else "<a:ln><a:noFill/></a:ln>"
    )
    tx = "".join(paragraphs_xml) if paragraphs_xml else "<a:p/>"
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        f"{fill_xml}{ln_xml}"
        "</p:spPr>"
        f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>{tx}</p:txBody>'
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
        else "<a:ln><a:noFill/></a:ln>"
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
        f"<p:txBody>{body_pr}<a:lstStyle/>{''.join(paragraphs_xml) or '<a:p/>'}</p:txBody>"
        "</p:sp>"
    )


def _placeholder_shape(
    seq: _ShapeSeq,
    ph: PlaceholderSpec,
    paragraphs_xml: list[str],
    *,
    norm_autofit: bool = False,
) -> str:
    """Emit a native PowerPoint placeholder `<p:sp>` inheriting layout/master geometry and styles."""
    ph_attrs = []
    if ph.ph_type and ph.ph_type != "obj":
        ph_attrs.append(f'type="{_esc_attr(ph.ph_type)}"')
    if ph.idx is not None:
        ph_attrs.append(f'idx="{_esc_attr(ph.idx)}"')
    ph_xml = f"<p:ph {' '.join(ph_attrs)}/>" if ph_attrs else "<p:ph/>"
    body_pr = "<a:bodyPr><a:normAutofit/></a:bodyPr>" if norm_autofit else "<a:bodyPr/>"
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(ph.name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{ph_xml}</p:nvPr></p:nvSpPr>'
        "<p:spPr/>"
        f"<p:txBody>{body_pr}<a:lstStyle/>{''.join(paragraphs_xml) or '<a:p/>'}</p:txBody>"
        "</p:sp>"
    )


def _inherited_para(text: str, *, bold_lead: bool = False, level: int = 0, sz: int | None = None) -> str:
    """Emit a clean `<a:p>` that inherits font family, color, and bullets from the Slide Layout,
    optionally capping `sz` so long headings never overflow narrow placeholders."""
    raw = _clean(text)
    ppr = f'<a:pPr lvl="{level}"/>' if level > 0 else ""
    sz_attr = f' sz="{sz}"' if sz is not None else ""
    if not raw:
        return f"<a:p>{ppr}</a:p>"
    if bold_lead and "**" in raw:
        parts: list[str] = []
        pos = 0
        for m in _BOLD_SPAN_RE.finditer(raw):
            if m.start() > pos:
                parts.append(
                    f'<a:r><a:rPr lang="en-US"{sz_attr} dirty="0"/><a:t>{_esc_text(raw[pos : m.start()])}</a:t></a:r>'
                )
            parts.append(
                f'<a:r><a:rPr lang="en-US"{sz_attr} b="1" dirty="0"/><a:t>{_esc_text(m.group(1))}</a:t></a:r>'
            )
            pos = m.end()
        if pos < len(raw):
            parts.append(
                f'<a:r><a:rPr lang="en-US"{sz_attr} dirty="0"/><a:t>{_esc_text(raw[pos:])}</a:t></a:r>'
            )
        return f"<a:p>{ppr}{''.join(parts)}</a:p>"
    if bold_lead and ": " in raw:
        head, rest = raw.split(": ", 1)
        if 2 <= len(head) <= 44 and not head.startswith(("http", "www")):
            return (
                f"<a:p>{ppr}"
                f'<a:r><a:rPr lang="en-US"{sz_attr} b="1" dirty="0"/><a:t>{_esc_text(head + ": ")}</a:t></a:r>'
                f'<a:r><a:rPr lang="en-US"{sz_attr} dirty="0"/><a:t>{_esc_text(rest)}</a:t></a:r>'
                "</a:p>"
            )
    return f'<a:p>{ppr}<a:r><a:rPr lang="en-US"{sz_attr} dirty="0"/><a:t>{_esc_text(raw)}</a:t></a:r></a:p>'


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
    bullet_scheme: str | None = None,
    parse_bold: bool = True,
    font: str = "Calibri",
    scheme_slot: str | None = None,
    bold_scheme_slot: str | None = None,
    theme: DeckTheme | None = None,
) -> str:
    ppr_attrs = f' algn="{align}"'
    if bullet_color:
        bul_ind = max(180_000, round(sz * 175))
        ppr_attrs += f' marL="{bul_ind}" indent="-{bul_ind}"'
    inner_ppr: list[str] = [f'<a:lnSpc><a:spcPct val="{ln_spc_pct}"/></a:lnSpc>']
    if spc_bef > 0:
        inner_ppr.append(f'<a:spcBef><a:spcPts val="{spc_bef}"/></a:spcBef>')
    if spc_aft > 0:
        inner_ppr.append(f'<a:spcAft><a:spcPts val="{spc_aft}"/></a:spcAft>')
    prefix = ""
    f_esc = _esc_attr(font or "Calibri")
    if bullet_color:
        prefix = (
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{max(900, sz - 150)}" b="1" dirty="0">'
            f"<a:solidFill>{_color_xml(bullet_color, scheme_slot=bullet_scheme, theme=theme)}</a:solidFill>"
            f'<a:latin typeface="{f_esc}"/></a:rPr>'
            "<a:t>▪  </a:t>"
            "</a:r>"
        )
    runs = _runs_xml(
        text,
        sz=sz,
        color=color,
        bold=bold,
        bold_color=bold_color,
        font=font,
        parse_bold=parse_bold,
        scheme_slot=scheme_slot,
        bold_scheme_slot=bold_scheme_slot,
        theme=theme,
    )
    return f"<a:p><a:pPr{ppr_attrs}>{''.join(inner_ppr)}</a:pPr>{prefix}{runs}</a:p>"


def _slide_shell(shapes: list[str], *, bg_hex: str | None = None) -> str:
    bg_xml = (
        f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        if bg_hex
        else ""
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld>"
        f"{bg_xml}"
        "<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        + "".join(shapes)
        + "</p:spTree></p:cSld>"
        "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
        "</p:sld>"
    )
