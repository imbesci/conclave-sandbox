from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_qa.text_size import _extract_placeholder_default_style
from sandbox_mcp.pptx_render.drawing import _draw_cust_geom
from sandbox_mcp.pptx_render.painter import Placement, SlideLayer, SlidePainter
from sandbox_mcp.pptx_render.paragraphs import TextDefaults
from sandbox_mcp.pptx_render.text_boxes import _draw_text_box
from sandbox_mcp.pptx_templates.shape_reading import _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def _draw_shape(painter: SlidePainter, node: LET._Element, layer: SlideLayer, placement: Placement) -> None:
    placeholder = node.find(f".//{{{_NS_P}}}ph")
    if layer.skip_placeholders and placeholder is not None:
        return
    x, y, cx, cy = _extract_xfrm_bounds(node)
    kind: str | None = None
    index: str | None = None
    if placeholder is not None:
        kind = (placeholder.get("type") or "obj").strip()
        index = placeholder.get("idx")
        if cx <= 0 or cy <= 0:
            x, y, cx, cy = _inherited_bounds(painter, kind, index) or (x, y, cx, cy)
    if cx <= 0 or cy <= 0:
        return
    left, top, w, h = placement.box(painter.size, x, y, cx, cy)
    box = (left, top, max(1.0, w), max(1.0, h))
    _draw_outline(painter, node, box)
    text_body = node.find(f"{{{_NS_P}}}txBody")
    if text_body is not None:
        _draw_text_box(painter, text_body, box, _text_defaults(painter, kind, index))


def _inherited_bounds(
    painter: SlidePainter, kind: str, index: str | None
) -> tuple[int, int, int, int] | None:
    bounds = painter.look.placeholder_bounds
    return (
        bounds.get((kind, index))
        or bounds.get((kind, None))
        or (bounds.get(("body", None)) if kind == "obj" else None)
    )


def _text_defaults(painter: SlidePainter, kind: str | None, index: str | None) -> TextDefaults:
    look, scale = painter.look, painter.size.text_scale
    if not kind:
        return TextDefaults(int(1400 * scale), False, "l", look.text_color, look.serif)
    size, bold, align, color = _extract_placeholder_default_style(
        look.layout_root,
        look.master_root,
        kind,
        index,
        scale=scale,
        clr_scheme=look.clr_scheme,
        clr_map=look.clr_map,
    )
    return TextDefaults(size, bold, align or "l", color or look.text_color, look.serif)


def _draw_outline(painter: SlidePainter, node: LET._Element, box: tuple[float, float, float, float]) -> None:
    """Draw the fill and the border of a shape, in its form."""
    props = node.find(f"{{{_NS_P}}}spPr")
    if props is None:
        return
    x, y, w, h = box
    fill = painter.look.fill_of(props)
    line = props.find(f"{{{_NS_A}}}ln")
    border = painter.look.fill_of(line)
    border_w = 0
    if border and line is not None:
        border_w = max(1, min(32, round(_safe_int(line.get("w"), 12_700) * painter.size.y_scale)))
    custom_form = props.find(f"{{{_NS_A}}}custGeom")
    if custom_form is not None:
        _draw_cust_geom(painter.draw, custom_form, x, y, w, h, fill, border, border_w)
        return
    if not fill and not border:
        return
    form = props.find(f"{{{_NS_A}}}prstGeom")
    name = (form.get("prst") or "rect") if form is not None else "rect"
    corners = [x, y, x + w, y + h]
    if name == "ellipse":
        painter.draw.ellipse(corners, fill=fill, outline=border, width=border_w)
    elif name == "roundRect":
        painter.draw.rounded_rectangle(
            corners, radius=_corner_radius(form, w, h), fill=fill, outline=border, width=border_w
        )
    elif name == "line":
        painter.draw.line([(x, y), (x + w, y + h)], fill=border or fill, width=max(1, border_w))
    else:
        painter.draw.rectangle(corners, fill=fill, outline=border, width=border_w)


def _corner_radius(form: LET._Element, w: float, h: float) -> int:
    share = 12_000
    guide = form.find(f"{{{_NS_A}}}avLst/{{{_NS_A}}}gd")
    formula = (guide.get("fmla") or "") if guide is not None else ""
    if formula.startswith("val ") and len(formula.split()) >= 2:
        share = _safe_int(formula.split()[1], 12_000)
    shortest = min(w, h)
    return max(2, min(int(shortest * 0.45), int(shortest * (max(0, min(50_000, share)) / 100_000.0))))
