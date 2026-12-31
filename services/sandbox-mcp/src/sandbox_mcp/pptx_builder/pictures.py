from __future__ import annotations

from sandbox_mcp.pptx_builder.shapes import _ShapeSeq
from sandbox_mcp.pptx_builder.text_xml import _esc_attr


def _pic_shape(
    seq: _ShapeSeq,
    name: str,
    rid: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    src_rect: tuple[int, int, int, int] | None = None,
) -> str:
    crop_xml = (
        f'<a:srcRect l="{src_rect[0]}" t="{src_rect[1]}" r="{src_rect[2]}" b="{src_rect[3]}"/>'
        if src_rect
        else ""
    )
    return (
        "<p:pic>"
        f'<p:nvPicPr><p:cNvPr id="{seq.next()}" name="{_esc_attr(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/>{crop_xml}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</p:spPr>"
        "</p:pic>"
    )
