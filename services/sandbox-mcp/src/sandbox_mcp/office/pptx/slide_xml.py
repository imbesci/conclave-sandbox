from __future__ import annotations

import html as html_mod
from typing import Any

from sandbox_mcp.office.xml_basics import strip_xml_ctrl


def _xml_esc_attr(val: Any) -> str:
    return html_mod.escape(strip_xml_ctrl(val), quote=True)


def _xml_esc_text(val: Any) -> str:
    return html_mod.escape(strip_xml_ctrl(val), quote=False)


def _pptx_textbox(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    paragraphs: list[tuple[str, int, str, bool]],
    *,
    fill_hex: str | None = None,
) -> str:
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    p_xml = []
    for text, sz_hundredths, color_hex, bold in paragraphs:
        b_attr = ' b="1"' if bold else ""
        p_xml.append(
            "<a:p><a:r>"
            f'<a:rPr lang="en-US" sz="{sz_hundredths}"{b_attr}><a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill></a:rPr>'
            f"<a:t>{_xml_esc_text(text)}</a:t>"
            "</a:r></a:p>"
        )
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{_xml_esc_attr(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f"{fill_xml}"
        "</p:spPr>"
        f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{"".join(p_xml)}</p:txBody>'
        "</p:sp>"
    )


def _pptx_table_frame(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    columns: list[str],
    rows: list[list[Any]],
) -> str:
    ncols = max(1, len(columns))
    col_w = cx // ncols
    grid_cols = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(ncols))

    def _cell(text: str, *, header: bool = False, alt: bool = False) -> str:
        fill = "1E3F9E" if header else ("F4F7FC" if alt else "FFFFFF")
        color = "FFFFFF" if header else "2B2D33"
        b_attr = ' b="1"' if header else ""
        return (
            "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>"
            f'<a:p><a:r><a:rPr lang="en-US" sz="1300"{b_attr}><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:rPr>'
            f"<a:t>{_xml_esc_text(text)}</a:t></a:r></a:p></a:txBody>"
            f'<a:tcPr><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill></a:tcPr></a:tc>'
        )

    tr_xml = [f'<a:tr h="420000">{"".join(_cell(str(c), header=True) for c in columns)}</a:tr>']
    for r_i, row in enumerate(rows):
        padded = list(row) + [""] * max(0, ncols - len(row))
        tr_xml.append(
            f'<a:tr h="360000">{"".join(_cell(str(v), alt=(r_i % 2 == 1)) for v in padded[:ncols])}</a:tr>'
        )

    return (
        "<p:graphicFrame>"
        f'<p:nvGraphicFramePr><p:cNvPr id="{shape_id}" name="{_xml_esc_attr(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_xml)}</a:tbl>'
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )


def _pptx_slide_xml(shapes: list[str], *, bg_hex: str = "FFFFFF") -> str:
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
        "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
        "</p:sld>"
    )
