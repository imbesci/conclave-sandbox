"""A new presentation without a template: one master, one layout and a built-in or brand theme."""

from __future__ import annotations

from typing import Any

from sandbox_mcp.office.pptx.assets import _make_slide_image_asset, _prepare_logo_assets
from sandbox_mcp.office.pptx.base_parts import (
    _PPTX_SLIDE_LAYOUT_RELS,
    _PPTX_SLIDE_LAYOUT_XML,
    _PPTX_SLIDE_MASTER_RELS,
    _pptx_slide_master_xml,
)
from sandbox_mcp.office.pptx.deck_plan import DeckPlan, table_section
from sandbox_mcp.office.pptx.finishing import finish_new_deck, tidy_media
from sandbox_mcp.office.pptx.media import _pptx_slide_rels_xml
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.xml_names import _CT_PPTX_MAIN, _CT_SLIDE, _REL_SLIDE, _REL_SLIDE_MASTER
from sandbox_mcp.pptx_builder.assets import SlideAssets, SlideImageAsset
from sandbox_mcp.pptx_builder.content_slide import build_modern_content_slide
from sandbox_mcp.pptx_builder.cover_slide import build_cover_slide
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide
from sandbox_mcp.pptx_builder.provenance_slide import build_provenance_appendix_slide
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.theme_writing import build_ooxml_theme_xml


def create_built_in_deck(
    plan: DeckPlan, *, logo_bytes: bytes | None, logo_dark_bytes: bytes | None
) -> tuple[bytes, dict[str, Any]]:
    if any(section["clone_slide"] is not None for section in plan.sections):
        raise ValueError("clone_slide requires template_path or template_artifact_id")
    deck = _BuiltInDeck(plan, logo_bytes, logo_dark_bytes)
    if not plan.omit_cover:
        deck.add_cover()
    for index, section in enumerate(plan.sections):
        if section["layout_low"] == "section":
            deck.add_divider(section)
        else:
            deck.add_section(index, section)
    for table in plan.tables:
        deck.add_table(table)
    if plan.include_provenance_slide:
        deck.add_provenance()
    return deck.finish()


class _BuiltInDeck:
    def __init__(self, plan: DeckPlan, logo_bytes: bytes | None, logo_dark_bytes: bytes | None) -> None:
        self.plan = plan
        self.theme = resolve_theme(plan.theme, brand=plan.brand)
        self.parts: dict[str, bytes] = {
            "ppt/slideMasters/slideMaster1.xml": _pptx_slide_master_xml(is_dark=self.theme.is_dark).encode(),
            "ppt/slideMasters/_rels/slideMaster1.xml.rels": _PPTX_SLIDE_MASTER_RELS.encode(),
            "ppt/slideLayouts/slideLayout1.xml": _PPTX_SLIDE_LAYOUT_XML.encode(),
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _PPTX_SLIDE_LAYOUT_RELS.encode(),
            "ppt/theme/theme1.xml": _theme_xml(self.theme).encode(),
        }
        logo_light, logo_dark = _prepare_logo_assets(
            self.parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes
        )
        self.cover_logo = logo_dark or logo_light
        self.content_logo = (logo_dark or logo_light) if self.theme.is_dark else (logo_light or logo_dark)
        self.media: list[tuple[str, bytes]] = []
        self.media_counter = [0]
        self.slides: list[tuple[str, str | None, list[tuple[str, str]]]] = []
        self.divider_num = 0

    def add_cover(self) -> None:
        plan = self.plan
        slide_xml, rels = build_cover_slide(
            title=plan.title,
            subtitle=plan.subtitle,
            date_label=plan.date_label,
            watermark=plan.footer,
            theme=self.theme,
            kicker=plan.cover_kicker,
            logo=self.cover_logo,
        )
        self.slides.append((slide_xml, plan.cover_notes, rels))

    def add_divider(self, section: dict[str, Any]) -> None:
        self.divider_num += 1
        slide_xml, rels = build_section_divider_slide(
            section_num=self.divider_num,
            heading=section["heading"],
            subtitle=section["subtitle"] or section["text"],
            watermark=self.plan.footer,
            theme=self.theme,
            logo=self.cover_logo,
        )
        self.slides.append((slide_xml, section["notes"], rels))

    def add_section(self, index: int, section: dict[str, Any]) -> None:
        image = _make_slide_image_asset(self.plan.images.get(index), section["image"])
        slide_xml, rels = self._content_slide(section, image, warnings=self.plan.warnings)
        self.slides.append((slide_xml, section["notes"], rels))

    def add_table(self, table: dict[str, Any]) -> None:
        slide_xml, rels = self._content_slide(table_section(table))
        self.slides.append((slide_xml, str(table["notes"]) if table.get("notes") else None, rels))

    def add_provenance(self) -> None:
        prov = self.plan.provenance
        slide_xml, rels = build_provenance_appendix_slide(
            space_id=prov.space_id,
            epoch=prov.epoch,
            task_id=prov.task_id,
            root_task_id=prov.root_task_id,
            generated_at=prov.generated_at,
            sources=list(prov.sources or []),
            deck_title=self.plan.title,
            slide_num=len(self.slides) + 1,
            total_slides=self.plan.total_slides,
            watermark=self.plan.footer,
            theme=self.theme,
        )
        self.slides.append((slide_xml, None, rels))

    def finish(self) -> tuple[bytes, dict[str, Any]]:
        self.parts.update(self.media)
        for number, (slide_xml, _, rels) in enumerate(self.slides, start=1):
            self.parts[f"ppt/slides/slide{number}.xml"] = slide_xml.encode()
            self.parts[f"ppt/slides/_rels/slide{number}.xml.rels"] = _pptx_slide_rels_xml(rels).encode()
        self.parts.update(_package_parts(len(self.slides), self.theme))
        tidy_media(self.parts)
        for number, (_, notes, _) in enumerate(self.slides, start=1):
            if notes:
                _write_notes_slide(self.parts, f"ppt/slides/slide{number}.xml", notes)
        return finish_new_deck(
            self.plan, self.parts, self.theme, {"theme_applied": self.theme.name, "template_used": False}
        )

    def _content_slide(
        self,
        section: dict[str, Any],
        image: SlideImageAsset | None = None,
        warnings: list[str] | None = None,
    ) -> tuple[str, list[tuple[str, str]]]:
        return build_modern_content_slide(
            section=section,
            deck_title=self.plan.title,
            slide_num=len(self.slides) + 1,
            total_slides=self.plan.total_slides,
            watermark=self.plan.footer,
            theme=self.theme,
            assets=SlideAssets(
                media_out=self.media,
                media_counter=self.media_counter,
                custom_fonts=self.plan.custom_fonts,
                warnings=warnings,
            ),
            logo=self.content_logo,
            slide_image=image,
        )


def _theme_xml(theme: DeckTheme) -> str:
    return build_ooxml_theme_xml(
        name=theme.brand_name or theme.name,
        dk1=theme.bg if theme.is_dark else theme.title,
        lt1=theme.title if theme.is_dark else theme.bg,
        dk2=theme.surface if theme.is_dark else theme.table_hdr_bg,
        lt2=theme.text if theme.is_dark else theme.surface,
        accents=theme.chart_palette,
        major_font=theme.heading_font,
        minor_font=theme.body_font,
    )


def _package_parts(slide_count: int, theme: DeckTheme) -> dict[str, bytes]:
    overrides = [
        f'<Override PartName="/ppt/presentation.xml" ContentType="{_CT_PPTX_MAIN}"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    overrides.extend(
        f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="{_CT_SLIDE}"/>'
        for i in range(1, slide_count + 1)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>' + "".join(overrides) + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )
    sld_ids = "".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, slide_count + 1))
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f"<p:sldIdLst>{sld_ids}</p:sldIdLst>"
        f'<p:sldSz cx="{theme.slide_w}" cy="{theme.slide_h}" type="screen16x9"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{_REL_SLIDE_MASTER}" Target="slideMasters/slideMaster1.xml"/>'
        + "".join(
            f'<Relationship Id="rId{i + 1}" Type="{_REL_SLIDE}" Target="slides/slide{i}.xml"/>'
            for i in range(1, slide_count + 1)
        )
        + "</Relationships>"
    )
    return {
        "[Content_Types].xml": content_types.encode(),
        "_rels/.rels": root_rels.encode(),
        "ppt/presentation.xml": pres_xml.encode(),
        "ppt/_rels/presentation.xml.rels": pres_rels.encode(),
    }
