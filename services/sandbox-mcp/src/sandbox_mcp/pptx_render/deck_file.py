"""The presentation being previewed: its slides, and the layout, the master and the look each of them has."""

from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _ordered_slide_parts
from sandbox_mcp.pptx_render.colors import _resolve_bg_color
from sandbox_mcp.pptx_render.painter import SlideLook, _is_serif
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template
from sandbox_mcp.pptx_templates.layouts import LayoutSpec
from sandbox_mcp.pptx_templates.package_paths import _parse_xml, _rel_path_for, _resolve_part_key
from sandbox_mcp.pptx_templates.theme_reading import _apply_clr_map_override
from sandbox_mcp.pptx_templates.xml_names import _NS_REL, _REL_SLIDE_LAYOUT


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

    def layout_and_master(self, slide: str) -> tuple[str | None, str | None]:
        layout_part = self._layout_part(slide)
        layout = self._layouts.get(layout_part or "")
        return layout_part, layout.master_part if layout else self.catalog.master_part

    def _layout_part(self, slide: str) -> str | None:
        rels = self.xml(_rel_path_for(slide))
        if rels is None:
            return None
        for rel in rels.findall(f"{{{_NS_REL}}}Relationship"):
            if rel.get("Type") == _REL_SLIDE_LAYOUT:
                return _resolve_part_key(self.parts, slide, rel.get("Target", "")) or None
        return None

    def look_of(
        self, slide_root: LET._Element, layout_part: str | None, master_part: str | None
    ) -> SlideLook:
        layout = self._layouts.get(layout_part or "")
        source = layout or self.catalog
        layout_root, master_root = self.xml(layout_part), self.xml(master_part)
        clr_scheme = source.clr_scheme
        clr_map = _apply_clr_map_override(source.clr_map, slide_root)
        background = (
            _resolve_bg_color(slide_root, clr_scheme, clr_map)
            or _resolve_bg_color(layout_root, clr_scheme, clr_map)
            or _resolve_bg_color(master_root, clr_scheme, clr_map)
            or (layout.bg_hex if layout else None)
            or self.catalog.master_bg_hex
            or clr_scheme.get(clr_map.get("bg1", "lt1"))
            or "FFFFFF"
        )
        return SlideLook(
            clr_scheme=clr_scheme,
            clr_map=clr_map,
            background=background,
            text_color=clr_scheme.get(clr_map.get("tx1", "dk1")) or "1E293B",
            serif=_is_serif(source.major_font),
            placeholder_bounds=_placeholder_bounds(layout),
            layout_root=layout_root,
            master_root=master_root,
        )


def _placeholder_bounds(
    layout: LayoutSpec | None,
) -> dict[tuple[str, str | None], tuple[int, int, int, int]]:
    bounds: dict[tuple[str, str | None], tuple[int, int, int, int]] = {}
    for placeholder in layout.placeholders if layout else ():
        if placeholder.cx > 0 and placeholder.cy > 0:
            box = (placeholder.x, placeholder.y, placeholder.cx, placeholder.cy)
            bounds[(placeholder.ph_type, placeholder.idx)] = box
            bounds.setdefault((placeholder.ph_type, None), box)
    return bounds
