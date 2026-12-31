"""A new presentation made from a corporate template: its masters, layouts, theme and icons are kept."""

from __future__ import annotations

from typing import Any

from sandbox_mcp.office.pptx.assets import _make_slide_image_asset, _prepare_logo_assets
from sandbox_mcp.office.pptx.deck_plan import DeckPlan, last_media_number, table_section
from sandbox_mcp.office.pptx.finishing import finish_new_deck, tidy_media
from sandbox_mcp.office.pptx.inline_edits import _apply_inline_slide_edits
from sandbox_mcp.office.pptx.media import _REL_IMAGE
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.pictures import _clone_edit_warnings
from sandbox_mcp.office.pptx.removing import _remove_slides_and_prune
from sandbox_mcp.office.pptx.slide_parts import _pick_layout_for_section, _read_slide_notes_text
from sandbox_mcp.office.pptx.templates import _strip_pptx_template_metadata
from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts
from sandbox_mcp.pptx_builder.assets import BrandLogoAsset, SlideImageAsset
from sandbox_mcp.pptx_builder.icons import PackIconContext
from sandbox_mcp.pptx_builder.provenance_slide import build_provenance_appendix_slide
from sandbox_mcp.pptx_builder.template_content import build_template_content_slide
from sandbox_mcp.pptx_builder.template_cover import build_template_cover_slide, build_template_divider_slide
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme as _resolve_pptx_theme
from sandbox_mcp.pptx_templates.colors import is_dark_color
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template
from sandbox_mcp.pptx_templates.layouts import LayoutSpec
from sandbox_mcp.pptx_templates.part_names import (
    normalize_template_content_types as _normalize_pptx_template_cts,
)
from sandbox_mcp.pptx_templates.slide_cloning import clone_pptx_slide, register_new_slide
from sandbox_mcp.pptx_templates.theme_writing import update_pptx_theme_part as _update_pptx_theme_part

_FIELDS_A_CLONE_IGNORES = (
    "heading",
    "title",
    "bullets",
    "text",
    "metrics",
    "chart",
    "table",
    "columns",
    "icon_items",
    "steps",
    "callout",
)


def create_deck_from_template(
    plan: DeckPlan, template_bytes: bytes, *, logo_bytes: bytes | None, logo_dark_bytes: bytes | None
) -> tuple[bytes, dict[str, Any]]:
    deck = _TemplateDeck(plan, template_bytes, logo_bytes, logo_dark_bytes)
    if not plan.omit_cover:
        deck.add_cover()
    for index, section in enumerate(plan.sections):
        if section["clone_slide"] is not None:
            deck.add_clone(index, section)
        elif section["layout_low"] == "section":
            deck.add_divider(section)
        else:
            deck.add_section(index, section)
    for table in plan.tables:
        deck.add_table(table)
    if plan.include_provenance_slide:
        deck.add_provenance()
    return deck.finish()


def _open_template(
    theme: str | dict[str, Any] | None, brand: dict[str, Any] | None, template_bytes: bytes | None
):
    validate_office_input_bounds(template_bytes)
    if template_bytes[:4] != b"PK\x03\x04":
        raise ValueError("corporate template must be an OOXML .pptx or .potx file")
    parts = _read_zip_parts(template_bytes)
    if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
        raise ValueError("corporate template is missing ppt/presentation.xml")
    _sanitize_ooxml_parts(parts)
    _normalize_pptx_template_cts(parts)

    cat = _inspect_pptx_template(parts)
    if not cat.layouts:
        raise ValueError("corporate template contains no slide layouts")
    deck_theme = _resolve_pptx_theme(theme, brand=brand, template_catalog=cat)
    if isinstance(brand, dict) and brand.get("update_template_theme"):
        _update_pptx_theme_part(
            parts,
            colors=brand.get("colors") if isinstance(brand.get("colors"), dict) else None,
            heading_font=deck_theme.heading_font,
            body_font=deck_theme.body_font,
            theme_name=deck_theme.brand_name or deck_theme.name,
        )
    return parts, cat, deck_theme


class _TemplateDeck:
    def __init__(
        self,
        plan: DeckPlan,
        template_bytes: bytes,
        logo_bytes: bytes | None,
        logo_dark_bytes: bytes | None,
    ) -> None:
        self.plan = plan
        self.template_bytes = template_bytes
        self.parts, self.catalog, self.theme = _open_template(plan.theme, plan.brand, template_bytes)
        self.logo_light, self.logo_dark = _prepare_logo_assets(
            self.parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes
        )
        self.template_slides = _pptx_ordered_slide_parts(self.parts)
        self.pack_icons = (
            PackIconContext(src_parts=self.parts, icons=list(self.catalog.icons))
            if self.catalog.icons
            else None
        )
        self.media_counter = [last_media_number(self.parts)]
        self.layouts_used: list[str] = []
        self.slide_num = 1
        self.divider_num = 0

    def add_cover(self) -> None:
        plan = self.plan
        layout = self._pick_layout(
            for_shapes=("blank", "cover", "title_only"), for_layouts=("cover", "title_only", "blank")
        )
        slide = build_template_cover_slide(
            layout=layout,
            title=plan.title,
            subtitle=plan.subtitle,
            date_label=plan.date_label,
            watermark=plan.footer,
            theme=self.theme,
            kicker=plan.cover_kicker,
            logo=self._logo_on(layout),
            warnings=plan.warnings,
        )
        self._add_slide(slide, layout, plan.cover_notes)

    def add_divider(self, section: dict[str, Any]) -> None:
        self.divider_num += 1
        layout = self._pick_layout(
            for_shapes=("blank", "section", "cover", "title_only"),
            for_layouts=("section", "cover", "title_only", "blank"),
            name=section["layout"],
        )
        slide = build_template_divider_slide(
            layout=layout,
            section_num=self.divider_num,
            heading=section["heading"],
            subtitle=section["subtitle"] or section["text"],
            watermark=self.plan.footer,
            theme=self.theme,
            logo=self._logo_on(layout),
            warnings=self.plan.warnings,
        )
        self._add_slide(slide, layout, section["notes"])

    def add_section(self, index: int, section: dict[str, Any]) -> None:
        image = _make_slide_image_asset(self.plan.images.get(index), section["image"])
        layout = _pick_layout_for_section(
            self.catalog, section, has_image=(image is not None), warnings=self.plan.warnings
        )
        assert layout is not None
        self._add_content(section, layout, image, section["notes"])

    def add_table(self, table: dict[str, Any]) -> None:
        layout = self._pick_layout(
            for_shapes=("blank", "title_only", "content"), for_layouts=("title_only", "content", "blank")
        )
        notes = str(table["notes"]) if table.get("notes") else None
        self._add_content(table_section(table), layout, None, notes)

    def add_provenance(self) -> None:
        prov = self.plan.provenance
        layout = self._pick_layout(
            for_shapes=("blank", "title_only", "content"), for_layouts=("title_only", "content", "blank")
        )
        slide = build_provenance_appendix_slide(
            space_id=prov.space_id,
            epoch=prov.epoch,
            task_id=prov.task_id,
            root_task_id=prov.root_task_id,
            generated_at=prov.generated_at,
            sources=list(prov.sources or []),
            deck_title=self.plan.title,
            slide_num=self.slide_num,
            total_slides=self.plan.total_slides,
            watermark=self.plan.footer,
            theme=self.theme,
            template_layout=layout,
            styling_mode=self.catalog.styling_mode,
        )
        self._add_slide(slide, layout, None)

    def add_clone(self, index: int, section: dict[str, Any]) -> None:
        plan, parts = self.plan, self.parts
        template_index = int(section["clone_slide"])
        if not (0 <= template_index < len(self.template_slides)):
            raise ValueError(
                f"clone_slide index {template_index} out of range (template has {len(self.template_slides)} slide(s))"
            )
        slide_part, _ = clone_pptx_slide(
            parts, self.template_slides[template_index][2], copy_notes=(section["notes"] is None)
        )
        edit_report = _apply_inline_slide_edits(
            parts,
            slide_part,
            replacements=section["replacements"],
            shape_updates=section["shape_updates"],
            table_updates=section["table_updates"],
            replace_image_bytes=plan.images.get(index),
        )
        raw_section = plan.raw_sections[index] if isinstance(plan.raw_sections[index], dict) else {}
        plan.warnings.extend(
            _clone_edit_warnings(
                f"section {index + 1} (clone_slide={template_index})",
                edit_report,
                ignored_fields=[name for name in _FIELDS_A_CLONE_IGNORES if raw_section.get(name)],
            )
        )
        if section["notes"]:
            _write_notes_slide(parts, slide_part, section["notes"])
        elif index == 0 and plan.omit_cover:
            existing_notes = _read_slide_notes_text(parts, slide_part)
            _write_notes_slide(
                parts,
                slide_part,
                f"{existing_notes}\n\n{plan.cover_notes}" if existing_notes else plan.cover_notes,
            )
        self.layouts_used.append(f"clone:{template_index}")
        self.slide_num += 1

    def finish(self) -> tuple[bytes, dict[str, Any]]:
        _remove_slides_and_prune(self.parts, self.template_slides)
        _strip_pptx_template_metadata(self.parts)
        tidy_media(self.parts)
        icons_used = self.pack_icons.used_icons[:40] if self.pack_icons else []
        return finish_new_deck(
            self.plan,
            self.parts,
            self.theme,
            {
                "theme_applied": self.theme.name[:64],
                "template_used": True,
                "layouts_used": [name[:80] for name in self.layouts_used[:40]],
                **({"pack_icons_used": icons_used} if icons_used else {}),
            },
            preserve_from_original=self.template_bytes,
            strip_source_metadata=True,
        )

    def _pick_layout(
        self, *, for_shapes: tuple[str, ...], for_layouts: tuple[str, ...], name: Any = None
    ) -> LayoutSpec:
        """A template drawn with plain shapes gets an empty layout, one with real layouts the best match."""
        if self.catalog.styling_mode == "slide_shapes":
            layout = self.catalog.pick_layout(prefer_roles=for_shapes)
        else:
            layout = self.catalog.pick_layout(name_or_role=name, prefer_roles=for_layouts)
        assert layout is not None
        return layout

    def _logo_on(self, layout: LayoutSpec) -> BrandLogoAsset | None:
        dark = is_dark_color(layout.bg_hex) if layout.bg_hex else self.theme.is_dark
        return (self.logo_dark or self.logo_light) if dark else (self.logo_light or self.logo_dark)

    def _add_content(
        self, section: dict[str, Any], layout: LayoutSpec, image: SlideImageAsset | None, notes: str | None
    ) -> None:
        media: list[tuple[str, bytes]] = []
        slide = build_template_content_slide(
            layout=layout,
            section=section,
            deck_title=self.plan.title,
            slide_num=self.slide_num,
            total_slides=self.plan.total_slides,
            watermark=self.plan.footer,
            theme=self.theme,
            media_out=media,
            media_counter=self.media_counter,
            logo=self._logo_on(layout),
            slide_image=image,
            custom_fonts=self.plan.custom_fonts,
            styling_mode=self.catalog.styling_mode,
            warnings=self.plan.warnings,
            pack_icon_ctx=self.pack_icons,
        )
        self.parts.update(media)
        self._add_slide(slide, layout, notes)

    def _add_slide(
        self, slide: tuple[str, list[tuple[str, str]]], layout: LayoutSpec, notes: str | None
    ) -> None:
        slide_xml, image_rels = slide
        slide_part, _ = register_new_slide(
            self.parts,
            slide_xml.encode(),
            layout_part=layout.part,
            extra_rels=[(rid, _REL_IMAGE, target) for rid, target in image_rels],
        )
        if notes:
            _write_notes_slide(self.parts, slide_part, notes)
        self.layouts_used.append(layout.name)
        self.slide_num += 1
