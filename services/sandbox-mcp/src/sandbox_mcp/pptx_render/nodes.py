"""Draws the things on a slide, one after the other, and the ones inside a group in the place of the group."""

from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_render.limits import _local
from sandbox_mcp.pptx_render.painter import Placement, SlideLayer, SlidePainter
from sandbox_mcp.pptx_render.pictures import _draw_picture
from sandbox_mcp.pptx_render.shapes import _draw_shape
from sandbox_mcp.pptx_render.tables import _draw_table
from sandbox_mcp.pptx_templates.shape_reading import _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def _draw_nodes(painter: SlidePainter, parent: LET._Element, layer: SlideLayer, placement: Placement) -> None:
    for node in parent:
        if painter.shapes_left <= 0:
            break
        if _local(node.tag) in ("sp", "pic", "grpSp", "graphicFrame"):
            try:
                _draw_node(painter, node, layer, placement)
            except Exception:
                continue


def _draw_node(painter: SlidePainter, node: LET._Element, layer: SlideLayer, placement: Placement) -> None:
    painter.shapes_left -= 1
    kind = _local(node.tag)
    if kind == "sp":
        _draw_shape(painter, node, layer, placement)
    elif kind == "pic":
        _draw_picture(painter, node, layer, placement)
    elif kind == "graphicFrame":
        _draw_table(painter, node, placement)
    else:
        inner = _group_placement(node, placement)
        if inner is not None:
            _draw_nodes(painter, node, layer, inner)


def _group_placement(group: LET._Element, outer: Placement) -> Placement | None:
    props = group.find(f"{{{_NS_P}}}grpSpPr")
    transform = props.find(f"{{{_NS_A}}}xfrm") if props is not None else None
    if transform is None:
        return None
    x, y, w, h = _extract_xfrm_bounds(props)
    if w <= 0 or h <= 0:
        offset = transform.find(f"{{{_NS_A}}}off")
        extent = transform.find(f"{{{_NS_A}}}ext")
        if offset is not None and extent is not None:
            x, y = _safe_int(offset.get("x"), 0), _safe_int(offset.get("y"), 0)
            w, h = _safe_int(extent.get("cx"), 0), _safe_int(extent.get("cy"), 0)
    inner_x, inner_y = _pair(transform.find(f"{{{_NS_A}}}chOff"), "x", "y", 0, 0)
    inner_w, inner_h = _pair(transform.find(f"{{{_NS_A}}}chExt"), "cx", "cy", w, h)
    if w <= 0 or h <= 0 or inner_w <= 0 or inner_h <= 0:
        return None
    x_scale = outer.x_scale * (w / inner_w)
    y_scale = outer.y_scale * (h / inner_h)
    return Placement(
        x=outer.x + x * outer.x_scale - inner_x * x_scale,
        y=outer.y + y * outer.y_scale - inner_y * y_scale,
        x_scale=x_scale,
        y_scale=y_scale,
    )


def _pair(
    element: LET._Element | None, first: str, second: str, first_default: int, second_default: int
) -> tuple[int, int]:
    if element is None:
        return first_default, second_default
    return _safe_int(element.get(first), first_default), _safe_int(element.get(second), second_default)
