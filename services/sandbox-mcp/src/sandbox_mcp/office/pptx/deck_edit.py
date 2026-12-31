"""The presentation being edited, and what the operations have done to it so far."""

from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.pptx.templates import _load_saved_pptx_theme
from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts
from sandbox_mcp.pptx_builder.assets import PackIconContext
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template
from sandbox_mcp.pptx_templates.part_names import normalize_template_content_types


class DeckEdit:
    def __init__(self, data: bytes, *, title: str | None, watermark: str) -> None:
        self.title = title
        self.watermark = watermark
        self.parts = _read_zip_parts(data)
        normalize_template_content_types(self.parts)
        self.catalog = inspect_pptx_template(self.parts)
        self.saved_theme = _load_saved_pptx_theme(self.parts, self.catalog)
        self.pack_icons: PackIconContext | None = None
        self.slides: list[tuple[str, str, str]] = []
        self.warnings: list[str] = []
        self.touched_slides: set[str] = set()
        self.audit_all_slides = False
        self.theme_updated = False

    def use_slide_pack(self, pack_bytes: bytes) -> None:
        validate_office_input_bounds(pack_bytes)
        if pack_bytes[:4] != b"PK\x03\x04":
            raise ValueError("slide pack template must be an OOXML .pptx or .potx file")
        pack_parts = _read_zip_parts(pack_bytes)
        _sanitize_ooxml_parts(pack_parts)
        normalize_template_content_types(pack_parts)
        catalog = inspect_pptx_template(pack_parts)
        if catalog.icons:
            self.pack_icons = PackIconContext(src_parts=pack_parts, icons=list(catalog.icons))

    def list_slides(self) -> None:
        self.slides = _pptx_ordered_slide_parts(self.parts)

    def slide_at(self, index: Any) -> tuple[int, str]:
        """The number and the part of the slide an operation names."""
        number = int(index)
        if number < 0 or number >= len(self.slides):
            raise ValueError("slide_index out of range")
        return number, self.slides[number][2]

    def read(self, part: str) -> LET._Element:
        return _parse_xml(self.parts[part])

    def write_slide(self, part: str, root: LET._Element) -> None:
        self.parts[part] = _to_xml_bytes(root)
        self.touched_slides.add(part)
