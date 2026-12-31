from __future__ import annotations

import re
from typing import Any

from sandbox_mcp.office.pptx.assets import _make_slide_image_asset, _prepare_logo_assets
from sandbox_mcp.office.pptx.base_parts import (
    _PPTX_SLIDE_LAYOUT_RELS,
    _PPTX_SLIDE_LAYOUT_XML,
    _PPTX_SLIDE_MASTER_RELS,
    _pptx_slide_master_xml,
)
from sandbox_mcp.office.pptx.built_in_decks import (
    _append_provenance_slide,
    _built_in_theme,
    _normalize_sections,
    _write_built_in_deck,
)
from sandbox_mcp.office.pptx.media import _REL_IMAGE
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.slide_parts import _pick_layout_for_section
from sandbox_mcp.office.pptx.template_decks import (
    _add_provenance_slide,
    _clone_template_slide,
    _finish_template_deck,
    _open_template,
)
from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.pptx_builder.content_slide import build_modern_content_slide as _build_pptx_modern_slide
from sandbox_mcp.pptx_builder.cover_slide import build_cover_slide as _build_pptx_cover_slide
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide as _build_pptx_divider_slide
from sandbox_mcp.pptx_builder.icons import PackIconContext as _PptxPackIconContext
from sandbox_mcp.pptx_builder.template_content import (
    build_template_content_slide as _build_pptx_tpl_content_slide,
)
from sandbox_mcp.pptx_builder.template_cover import build_template_cover_slide as _build_pptx_tpl_cover_slide
from sandbox_mcp.pptx_builder.template_cover import (
    build_template_divider_slide as _build_pptx_tpl_divider_slide,
)
from sandbox_mcp.pptx_templates.colors import is_dark_color as _is_dark_color
from sandbox_mcp.pptx_templates.slide_cloning import register_new_slide as _register_pptx_slide


def create_pptx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "ic_memo_pptx",
    theme: str | dict[str, Any] | None = None,
    brand: dict[str, Any] | None = None,
    template_bytes: bytes | None = None,
    logo_bytes: bytes | None = None,
    logo_dark_bytes: bytes | None = None,
    slide_images: dict[int, bytes] | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    include_provenance_slide: bool = False,
    kicker: str | None = None,
    skip_cover: bool = False,
) -> tuple[bytes, dict[str, Any]]:
    """Create a corporate or executive OOXML `.pptx` deck supporting corporate `.pptx`/`.potx` template
    inheritance, custom Brand Kits, vector icons, logos, images, charts, tables, and Extend-HQ verification."""
    raw_sections = (
        list(sections)
        if sections is not None
        else (
            []
            if tables
            else [
                {"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}
            ]
        )
    )
    img_map = slide_images or {}
    norm_sections: list[dict[str, Any]] = []
    _normalize_sections(raw_sections, img_map, norm_sections)

    extra_tables = list(tables or [])
    omit_cover = bool(skip_cover) or (bool(norm_sections) and norm_sections[0]["clone_slide"] == 0)
    total_slides = (
        (0 if omit_cover else 1)
        + len(norm_sections)
        + len(extra_tables)
        + (1 if include_provenance_slide else 0)
    )
    if total_slides <= 0:
        raise ValueError("presentation must contain at least one slide")
    date_label = str(provenance.generated_at or "").split("T")[0] or "Conclave"
    slide_footer_wm = f"CONCLAVE VERIFIED · {date_label}"
    cover_kicker = (
        kicker or ("INVESTMENT COMMITTEE MEMORANDUM" if template == "ic_memo_pptx" else "EXECUTIVE BRIEFING")
    ).strip()
    cover_notes = "\n".join(
        [
            f"Conclave Provenance — {provenance.watermark}",
            f"Space: {provenance.space_id} (Epoch {provenance.epoch})",
            f"Task: {provenance.task_id} · Root: {provenance.root_task_id}",
            f"Generated (UTC): {provenance.generated_at}",
            *([f"Sources: {', '.join(provenance.sources[:12])}"] if provenance.sources else []),
        ]
    )

    layouts_used: list[str] = []
    build_warnings: list[str] = []

    if template_bytes is not None:
        parts, cat, deck_theme = _open_template(theme, brand, template_bytes)

        logo_light, logo_dark = _prepare_logo_assets(
            parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes
        )
        orig_ordered = _pptx_ordered_slide_parts(parts)
        pack_icon_ctx = _PptxPackIconContext(src_parts=parts, icons=list(cat.icons)) if cat.icons else None
        media_counter = [
            max(
                (
                    int(m.group(1))
                    for p in parts
                    if (
                        m := re.fullmatch(
                            r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)",
                            p,
                            re.IGNORECASE,
                        )
                    )
                ),
                default=0,
            )
        ]

        slide_cursor = 1
        if not omit_cover:
            cov_lay = (
                cat.pick_layout(prefer_roles=("blank", "cover", "title_only"))
                if cat.styling_mode == "slide_shapes"
                else cat.pick_layout(prefer_roles=("cover", "title_only", "blank"))
            )
            assert cov_lay is not None
            cov_dark = _is_dark_color(cov_lay.bg_hex) if cov_lay.bg_hex else deck_theme.is_dark
            cov_logo = (logo_dark or logo_light) if cov_dark else (logo_light or logo_dark)
            sxml, rels = _build_pptx_tpl_cover_slide(
                layout=cov_lay,
                title=title,
                subtitle=subtitle,
                date_label=date_label,
                watermark=slide_footer_wm,
                theme=deck_theme,
                kicker=cover_kicker,
                logo=cov_logo,
                warnings=build_warnings,
            )
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=cov_lay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            _write_notes_slide(parts, spart, cover_notes)
            layouts_used.append(cov_lay.name)
            slide_cursor += 1

        sec_divider_idx = 0
        for sec_idx, norm in enumerate(norm_sections):
            if norm["clone_slide"] is not None:
                _clone_template_slide(
                    raw_sections,
                    img_map,
                    norm,
                    omit_cover,
                    cover_notes,
                    layouts_used,
                    build_warnings,
                    parts,
                    orig_ordered,
                    sec_idx,
                )
                slide_cursor += 1
                continue

            if norm["layout_low"] == "section":
                sec_divider_idx += 1
                div_lay = (
                    cat.pick_layout(prefer_roles=("blank", "section", "cover", "title_only"))
                    if cat.styling_mode == "slide_shapes"
                    else cat.pick_layout(
                        name_or_role=norm["layout"], prefer_roles=("section", "cover", "title_only", "blank")
                    )
                )
                assert div_lay is not None
                div_dark = _is_dark_color(div_lay.bg_hex) if div_lay.bg_hex else deck_theme.is_dark
                div_logo = (logo_dark or logo_light) if div_dark else (logo_light or logo_dark)
                sxml, rels = _build_pptx_tpl_divider_slide(
                    layout=div_lay,
                    section_num=sec_divider_idx,
                    heading=norm["heading"],
                    subtitle=norm["subtitle"] or norm["text"],
                    watermark=slide_footer_wm,
                    theme=deck_theme,
                    logo=div_logo,
                    warnings=build_warnings,
                )
                spart, _ = _register_pptx_slide(
                    parts,
                    sxml.encode(),
                    layout_part=div_lay.part,
                    extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
                )
                if norm["notes"]:
                    _write_notes_slide(parts, spart, norm["notes"])
                layouts_used.append(div_lay.name)
                slide_cursor += 1
                continue

            s_img = _make_slide_image_asset(img_map.get(sec_idx), norm["image"])
            clay = _pick_layout_for_section(cat, norm, has_image=(s_img is not None), warnings=build_warnings)
            assert clay is not None
            slide_media: list[tuple[str, bytes]] = []
            c_dark = _is_dark_color(clay.bg_hex) if clay.bg_hex else deck_theme.is_dark
            c_logo = (logo_dark or logo_light) if c_dark else (logo_light or logo_dark)
            sxml, rels = _build_pptx_tpl_content_slide(
                layout=clay,
                section=norm,
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=slide_media,
                media_counter=media_counter,
                logo=c_logo,
                slide_image=s_img,
                custom_fonts=custom_fonts,
                styling_mode=cat.styling_mode,
                warnings=build_warnings,
                pack_icon_ctx=pack_icon_ctx,
            )
            for m_path, m_bytes in slide_media:
                parts[m_path] = m_bytes
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=clay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            if norm["notes"]:
                _write_notes_slide(parts, spart, norm["notes"])
            layouts_used.append(clay.name)
            slide_cursor += 1

        for tbl in extra_tables:
            tname = str(tbl.get("name") or tbl.get("heading") or tbl.get("title") or "Key Metrics")
            tlay = (
                cat.pick_layout(prefer_roles=("blank", "title_only", "content"))
                if cat.styling_mode == "slide_shapes"
                else cat.pick_layout(prefer_roles=("title_only", "content", "blank"))
            )
            assert tlay is not None
            slide_media = []
            t_dark = _is_dark_color(tlay.bg_hex) if tlay.bg_hex else deck_theme.is_dark
            sxml, rels = _build_pptx_tpl_content_slide(
                layout=tlay,
                section={
                    "heading": tname,
                    "kicker": str(tbl.get("kicker") or "DATA SUMMARY"),
                    "subtitle": str(tbl.get("subtitle") or ""),
                    "table": tbl,
                },
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=slide_media,
                media_counter=media_counter,
                logo=(logo_dark or logo_light) if t_dark else (logo_light or logo_dark),
                custom_fonts=custom_fonts,
                styling_mode=cat.styling_mode,
                warnings=build_warnings,
                pack_icon_ctx=pack_icon_ctx,
            )
            for m_path, m_bytes in slide_media:
                parts[m_path] = m_bytes
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=tlay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            if tbl.get("notes"):
                _write_notes_slide(parts, spart, str(tbl["notes"]))
            layouts_used.append(tlay.name)
            slide_cursor += 1

        if include_provenance_slide:
            _add_provenance_slide(
                title,
                provenance,
                total_slides,
                slide_footer_wm,
                layouts_used,
                parts,
                cat,
                deck_theme,
                slide_cursor,
            )

        return _finish_template_deck(
            title,
            provenance,
            template,
            template_bytes,
            layouts_used,
            build_warnings,
            parts,
            deck_theme,
            orig_ordered,
            pack_icon_ctx,
        )

    deck_theme, theme_xml = _built_in_theme(theme, brand, norm_sections)

    parts = {
        "ppt/slideMasters/slideMaster1.xml": _pptx_slide_master_xml(is_dark=deck_theme.is_dark).encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _PPTX_SLIDE_MASTER_RELS.encode(),
        "ppt/slideLayouts/slideLayout1.xml": _PPTX_SLIDE_LAYOUT_XML.encode(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _PPTX_SLIDE_LAYOUT_RELS.encode(),
        "ppt/theme/theme1.xml": theme_xml.encode(),
    }
    logo_light, logo_dark = _prepare_logo_assets(
        parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes
    )
    cover_logo = logo_dark or logo_light
    content_logo = (logo_dark or logo_light) if deck_theme.is_dark else (logo_light or logo_dark)

    media_parts: list[tuple[str, bytes]] = []
    media_counter = [0]
    slides: list[tuple[str, str | None, list[tuple[str, str]]]] = []

    slide_cursor = 1
    if not omit_cover:
        cov_xml, cov_rels = _build_pptx_cover_slide(
            title=title,
            subtitle=subtitle,
            date_label=date_label,
            watermark=slide_footer_wm,
            theme=deck_theme,
            kicker=cover_kicker,
            logo=cover_logo,
        )
        slides.append((cov_xml, cover_notes, cov_rels))
        slide_cursor += 1

    sec_divider_idx = 0
    for sec_idx, norm in enumerate(norm_sections):
        if norm["layout_low"] == "section":
            sec_divider_idx += 1
            sxml, rels = _build_pptx_divider_slide(
                section_num=sec_divider_idx,
                heading=norm["heading"],
                subtitle=norm["subtitle"] or norm["text"],
                watermark=slide_footer_wm,
                theme=deck_theme,
                logo=cover_logo,
            )
            slides.append((sxml, norm["notes"], rels))
        else:
            s_img = _make_slide_image_asset(img_map.get(sec_idx), norm["image"])
            sxml, rels = _build_pptx_modern_slide(
                section=norm,
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=media_parts,
                media_counter=media_counter,
                logo=content_logo,
                slide_image=s_img,
                custom_fonts=custom_fonts,
                warnings=build_warnings,
            )
            slides.append((sxml, norm["notes"], rels))
        slide_cursor += 1

    for tbl in extra_tables:
        tname = str(tbl.get("name") or tbl.get("heading") or tbl.get("title") or "Key Metrics")
        sxml, rels = _build_pptx_modern_slide(
            section={
                "heading": tname,
                "kicker": str(tbl.get("kicker") or "DATA SUMMARY"),
                "subtitle": str(tbl.get("subtitle") or ""),
                "table": tbl,
            },
            deck_title=title,
            slide_num=slide_cursor,
            total_slides=total_slides,
            watermark=slide_footer_wm,
            theme=deck_theme,
            media_out=media_parts,
            media_counter=media_counter,
            logo=content_logo,
            custom_fonts=custom_fonts,
        )
        slides.append((sxml, str(tbl["notes"]) if tbl.get("notes") else None, rels))
        slide_cursor += 1

    if include_provenance_slide:
        _append_provenance_slide(
            title, provenance, total_slides, slide_footer_wm, deck_theme, slide_cursor, slides
        )

    return _write_built_in_deck(
        title, provenance, template, build_warnings, parts, deck_theme, media_parts, slides
    )
