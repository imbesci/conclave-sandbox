from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.xml_basics import strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_W, _NS_XML

_DOCX_STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:docDefaults><w:rPrDefault><w:rPr>"
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/><w:color w:val="1B1E23"/>'
    "</w:rPr></w:rPrDefault></w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Title">'
    '<w:name w:val="Title"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="1E3F9E"/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Subtitle">'
    '<w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:before="0" w:after="200"/></w:pPr>'
    '<w:rPr><w:i/><w:color w:val="5A6475"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Heading1">'
    '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="0"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="1E3F9E"/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Heading2">'
    '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="180" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="2F5BD3"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="ListBullet">'
    '<w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:ind w:left="360" w:hanging="180"/><w:spacing w:after="80"/></w:pPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Watermark">'
    '<w:name w:val="Watermark"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:after="60"/></w:pPr>'
    '<w:rPr><w:i/><w:color w:val="5A6475"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr>'
    "</w:style>"
    "</w:styles>"
)


def _w_el(tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> LET._Element:
    el = LET.Element(f"{{{_NS_W}}}{tag}", attrib or {})
    if text is not None:
        el.text = strip_xml_ctrl(text)
    return el


def _make_docx_paragraph(
    text: str,
    *,
    style: str = "Normal",
    bold: bool = False,
    italic: bool = False,
    color_hex: str | None = None,
    size_half_pts: int | None = None,
) -> LET._Element:
    p = _w_el("p")
    ppr = LET.SubElement(p, f"{{{_NS_W}}}pPr")
    if style and style != "Normal":
        LET.SubElement(ppr, f"{{{_NS_W}}}pStyle", {f"{{{_NS_W}}}val": style})
    r = LET.SubElement(p, f"{{{_NS_W}}}r")
    if bold or italic or color_hex or size_half_pts:
        rpr = LET.SubElement(r, f"{{{_NS_W}}}rPr")
        if bold:
            LET.SubElement(rpr, f"{{{_NS_W}}}b")
        if italic:
            LET.SubElement(rpr, f"{{{_NS_W}}}i")
        if color_hex:
            LET.SubElement(rpr, f"{{{_NS_W}}}color", {f"{{{_NS_W}}}val": color_hex.lstrip("#")})
        if size_half_pts:
            LET.SubElement(rpr, f"{{{_NS_W}}}sz", {f"{{{_NS_W}}}val": str(size_half_pts)})
    t = LET.SubElement(r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
    t.text = strip_xml_ctrl(text)
    return p


def _make_docx_table(columns: list[str], rows: list[list[Any]]) -> LET._Element:
    tbl = _w_el("tbl")
    tblpr = LET.SubElement(tbl, f"{{{_NS_W}}}tblPr")
    LET.SubElement(tblpr, f"{{{_NS_W}}}tblW", {f"{{{_NS_W}}}w": "9360", f"{{{_NS_W}}}type": "dxa"})
    borders = LET.SubElement(tblpr, f"{{{_NS_W}}}tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        LET.SubElement(
            borders,
            f"{{{_NS_W}}}{side}",
            {
                f"{{{_NS_W}}}val": "single",
                f"{{{_NS_W}}}sz": "4",
                f"{{{_NS_W}}}space": "0",
                f"{{{_NS_W}}}color": "C9D6F2",
            },
        )
    all_rows = [(columns, True)] + [([str(v) for v in row], False) for row in rows]
    for r_idx, (vals, is_hdr) in enumerate(all_rows):
        tr = LET.SubElement(tbl, f"{{{_NS_W}}}tr")
        if is_hdr:
            trpr = LET.SubElement(tr, f"{{{_NS_W}}}trPr")
            LET.SubElement(trpr, f"{{{_NS_W}}}tblHeader")
        for cell_text in vals:
            tc = LET.SubElement(tr, f"{{{_NS_W}}}tc")
            tcpr = LET.SubElement(tc, f"{{{_NS_W}}}tcPr")
            if is_hdr:
                LET.SubElement(
                    tcpr, f"{{{_NS_W}}}shd", {f"{{{_NS_W}}}val": "clear", f"{{{_NS_W}}}fill": "1E3F9E"}
                )
            elif r_idx % 2 == 0:
                LET.SubElement(
                    tcpr, f"{{{_NS_W}}}shd", {f"{{{_NS_W}}}val": "clear", f"{{{_NS_W}}}fill": "F4F7FC"}
                )
            tc.append(
                _make_docx_paragraph(
                    str(cell_text),
                    bold=is_hdr,
                    color_hex="FFFFFF" if is_hdr else "1B1E23",
                    size_half_pts=20,
                )
            )
    return tbl
