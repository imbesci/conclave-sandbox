"""A presentation that is read slide by slide: each slide with its layout, its master and their colors."""

from __future__ import annotations

from dataclasses import dataclass

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _ordered_slide_parts
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template
from sandbox_mcp.pptx_templates.layouts import LayoutSpec
from sandbox_mcp.pptx_templates.package_paths import _parse_xml, _rel_path_for, _resolve_part_key
from sandbox_mcp.pptx_templates.theme_reading import _apply_clr_map_override
from sandbox_mcp.pptx_templates.xml_names import _NS_REL, _REL_SLIDE_LAYOUT

_Rect = tuple[int, int, int, int]


@dataclass(frozen=True)
class DeckSlide:
    part: str
    root: LET._Element
    layout: LayoutSpec | None
    layout_part: str | None
    layout_root: LET._Element | None
    master_part: str | None
    master_root: LET._Element | None
    clr_scheme: dict[str, str]
    clr_map: dict[str, str]

    @property
    def shows_layout(self) -> bool:
        return _shows_master(self.root)

    @property
    def shows_master(self) -> bool:
        return self.shows_layout and (self.layout_root is None or _shows_master(self.layout_root))

    def placeholder_bounds(self) -> dict[tuple[str, str | None], _Rect]:
        bounds: dict[tuple[str, str | None], _Rect] = {}
        for placeholder in self.layout.placeholders if self.layout else ():
            if placeholder.cx > 0 and placeholder.cy > 0:
                box = (placeholder.x, placeholder.y, placeholder.cx, placeholder.cy)
                bounds[(placeholder.ph_type, placeholder.idx)] = box
                bounds.setdefault((placeholder.ph_type, None), box)
        return bounds


class DeckFile:
    def __init__(self, parts: dict[str, bytes]) -> None:
        self.parts = parts
        self.catalog = inspect_pptx_template(parts)
        self.slides = _ordered_slide_parts(parts)
        self._layouts = {layout.part: layout for layout in self.catalog.layouts}
        self._parsed: dict[str, LET._Element | None] = {}

    def xml(self, part: str | None) -> LET._Element | None:
        if not part or part not in self.parts:
            return None
        if part not in self._parsed:
            try:
                self._parsed[part] = _parse_xml(self.parts[part])
            except Exception:
                self._parsed[part] = None
        return self._parsed[part]

    def slide(self, index: int) -> DeckSlide | None:
        """The slide at this place, or nothing when its XML cannot be read."""
        part = self.slides[index]
        root = self.xml(part)
        if root is None:
            return None
        layout_part = self._layout_part(part)
        layout = self._layouts.get(layout_part or "")
        source = layout or self.catalog
        return DeckSlide(
            part=part,
            root=root,
            layout=layout,
            layout_part=layout_part,
            layout_root=self.xml(layout_part),
            master_part=source.master_part,
            master_root=self.xml(source.master_part),
            clr_scheme=source.clr_scheme,
            clr_map=_apply_clr_map_override(source.clr_map, root),
        )

    def _layout_part(self, slide: str) -> str | None:
        rels = self.xml(_rel_path_for(slide))
        if rels is None:
            return None
        for rel in rels.findall(f"{{{_NS_REL}}}Relationship"):
            if rel.get("Type") == _REL_SLIDE_LAYOUT:
                return _resolve_part_key(self.parts, slide, rel.get("Target", "")) or None
        return None


def _placeholder_box(
    bounds: dict[tuple[str, str | None], _Rect], kind: str, index: str | None
) -> _Rect | None:
    return (
        bounds.get((kind, index))
        or bounds.get((kind, None))
        or (bounds.get(("body", None)) if kind == "obj" else None)
    )


def _shows_master(root: LET._Element) -> bool:
    return (root.get("showMasterSp") or "1").strip().lower() not in ("0", "false")
