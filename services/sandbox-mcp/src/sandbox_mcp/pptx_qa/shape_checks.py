from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _is_opaque_solid_fill, _safe_int
from sandbox_mcp.pptx_qa.deck_file import _placeholder_box, _Rect
from sandbox_mcp.pptx_qa.geometry import _point_in_rect
from sandbox_mcp.pptx_qa.master_shapes import _shape_name
from sandbox_mcp.pptx_qa.slide_record import AuditedText, SlideRecord
from sandbox_mcp.pptx_qa.text_height import _NO_SIZE, TextMeasure, _measure_text, _paragraph_text
from sandbox_mcp.pptx_templates.colors import contrast_ratio
from sandbox_mcp.pptx_templates.shape_reading import _extract_solid_fill_hex, _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P

_FOOTER_STARTS_AT = 0.88


def _check_shape(record: SlideRecord, node: LET._Element) -> None:
    rect = _extract_xfrm_bounds(node)
    placeholder = _placeholder_of(node)
    if placeholder and (rect[2] <= 0 or rect[3] <= 0):
        rect = _placeholder_box(record.placeholder_bounds, *placeholder) or rect
    if rect[2] <= 0 or rect[3] <= 0:
        return
    name = _shape_name(node, "Shape")
    props = node.find(f"{{{_NS_P}}}spPr")
    fill = _extract_solid_fill_hex(props, record.slide.clr_scheme, record.slide.clr_map)
    text_body = node.find(f"{{{_NS_P}}}txBody")
    paragraphs = text_body.findall(f"{{{_NS_A}}}p") if text_body is not None else []
    text = "\n".join(_paragraph_text(p) for p in paragraphs).strip()
    if fill and not text:
        _check_accent(record, name, rect, fill)
    if fill:
        record.filled_areas.append((rect, fill))
        if _is_opaque_solid_fill(props):
            record.covering_areas.append(rect)
    if text and text_body is not None:
        _check_text(record, name, text, rect, text_body, placeholder, fill)


def _placeholder_of(node: LET._Element) -> tuple[str, str | None] | None:
    placeholder = node.find(f".//{{{_NS_P}}}ph")
    if placeholder is None:
        return None
    return (placeholder.get("type") or "obj").strip(), placeholder.get("idx")


def _check_accent(record: SlideRecord, name: str, rect: _Rect, fill: str) -> None:
    """A thin bar of color is there to be seen: it must differ from what is under it."""
    if not _is_accent_bar(record, name, rect):
        return
    x, y, w, h = rect
    under = record.surface_at(x + w // 2, y + h // 2)
    contrast = contrast_ratio(fill, under)
    if contrast < 1.35:
        record.add_issue(
            "medium",
            "invisible_accent",
            name,
            f"Accent fill #{fill} blends into underlying surface #{under} (contrast {contrast:.2f}:1)",
        )


def _is_accent_bar(record: SlideRecord, name: str, rect: _Rect) -> bool:
    _, _, w, h = rect
    is_hairline = any(k in name for k in ("Rule", "Track", "Divider")) or min(w, h) <= int(
        24_000 * record.scale
    )
    if is_hairline or (w * h) / max(1, record.slide_w * record.slide_h) >= 0.06:
        return False
    return min(w, h) <= int(140_000 * record.scale) or any(
        k in name for k in ("Bar", "Accent", "Stripe", "Node")
    )


def _check_text(
    record: SlideRecord,
    name: str,
    text: str,
    rect: _Rect,
    text_body: LET._Element,
    placeholder: tuple[str, str | None] | None,
    fill: str | None,
) -> None:
    x, y, w, h = rect
    props = text_body.find(f"{{{_NS_A}}}bodyPr")
    shrinks = props is not None and props.find(f"{{{_NS_A}}}normAutofit") is not None
    side_insets = _inset_of(props, "lIns", 91_440) + _inset_of(props, "rIns", 91_440)
    end_insets = _inset_of(props, "tIns", 45_720) + _inset_of(props, "bIns", 45_720)
    paragraphs = text_body.findall(f"{{{_NS_A}}}p")
    measure = _measure_text(record, paragraphs, max(100_000, w - side_insets), placeholder)
    needed = round(measure.height * 12_700.0)
    _check_overflow(record, name, text, shrinks, needed, max(80_000, h - end_insets))
    needed_rect = rect if shrinks else (x, y, w, max(h, needed + end_insets))
    outside = record.inches_outside(needed_rect)
    if outside is not None:
        record.add_issue(
            "high" if outside > 0.15 * record.scale else "medium",
            "out_of_bounds",
            name,
            f"Text shape '{text[:36]}' extends {outside:.2f} in past slide edge",
        )
    _check_font_size(record, name, y, measure)
    _check_contrast(record, name, rect, measure, fill)
    record.texts.append(AuditedText(name, rect, needed_rect, text))


def _inset_of(props: LET._Element | None, name: str, default: int) -> int:
    return _safe_int(props.get(name) if props is not None else None, default)


def _check_overflow(
    record: SlideRecord, name: str, text: str, shrinks: bool, needed: int, available: int
) -> None:
    if needed > int(available * (1.45 if shrinks else 1.18)):
        record.add_issue(
            "medium" if shrinks else "high",
            "text_overflow",
            name,
            f"Text '{text[:42]}' estimated height ({needed / 914400:.2f} in) exceeds box ({available / 914400:.2f} in)",
        )
    elif not shrinks and needed > int(available * 1.07):
        record.add_issue(
            "medium",
            "text_overflow",
            name,
            f"Text '{text[:42]}' tightly exceeds box height ({needed / 914400:.2f} in vs {available / 914400:.2f} in)",
        )


def _check_font_size(record: SlideRecord, name: str, y: int, measure: TextMeasure) -> None:
    if measure.smallest >= _NO_SIZE or y >= int(record.slide_h * _FOOTER_STARTS_AT):
        return
    points = measure.smallest / 100.0
    normalized = points / record.scale
    if normalized < 7.8:
        record.add_issue(
            "medium",
            "tiny_font",
            name,
            f"Effective font size {points:.1f}pt ({normalized:.1f}pt normalized at {record.scale:.2f}x canvas) is below 8pt floor",
        )


def _check_contrast(
    record: SlideRecord, name: str, rect: _Rect, measure: TextMeasure, fill: str | None
) -> None:
    x, y, w, h = rect
    middle = (x + w // 2, y + h // 2)
    color = measure.color
    if not color or (not fill and any(_point_in_rect(*middle, picture) for picture in record.pictures)):
        return
    under = fill or record.surface_at(*middle)
    contrast = contrast_ratio(color, under)
    is_large = (measure.biggest / 100.0) >= (18.0 * record.scale)
    if contrast < 3.0:
        record.add_issue(
            "high", "low_contrast", name, f"Text #{color} on #{under} has poor contrast ({contrast:.2f}:1)"
        )
    elif not is_large and contrast < 3.8 and y < int(record.slide_h * _FOOTER_STARTS_AT):
        record.add_issue(
            "medium",
            "low_contrast",
            name,
            f"Body text #{color} on #{under} has low contrast ({contrast:.2f}:1)",
        )
