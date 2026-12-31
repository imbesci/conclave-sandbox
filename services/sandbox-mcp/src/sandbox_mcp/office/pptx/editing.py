from __future__ import annotations

import re
from typing import Any

import extend_slides
from lxml import etree as LET

from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.pptx.layout_checks import _qa_high_warnings, _safe_audit_pptx_layout
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.shape_text import (
    _autofit_edited_pptx_shape,
    _collect_slide_text_boxes,
    _shape_text_snapshot,
)
from sandbox_mcp.office.pptx.slide_operations import (
    _add_slide_from_operation,
    _apply_add_image,
    _apply_delete_slide,
    _apply_duplicate_slide,
    _apply_replace_image,
    _apply_table_cells,
    _insert_cloned_icon,
    _set_shape_text,
    _slides_to_search,
)
from sandbox_mcp.office.pptx.slide_parts import _insert_into_sp_tree, _safe_emu
from sandbox_mcp.office.pptx.templates import _load_saved_pptx_theme
from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts, _splice_pptx_paragraph_replace
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.xlsx.cell_operations import _OpSpec
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_A, _NS_OREL, _NS_P, _NS_REL
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts
from sandbox_mcp.pptx_builder.icons import PackIconContext as _PptxPackIconContext
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme as _resolve_pptx_theme
from sandbox_mcp.pptx_icons.names import resolve_icon_name as _resolve_pptx_icon_name
from sandbox_mcp.pptx_icons.rendering import render_icon_shapes as _render_pptx_icon_shapes
from sandbox_mcp.pptx_templates.icon_cloning import clone_harvested_icon_xml as _clone_pptx_harvested_icon
from sandbox_mcp.pptx_templates.icon_search import match_harvested_icon as _match_pptx_harvested_icon
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template
from sandbox_mcp.pptx_templates.package_paths import _rel_path_for as _pptx_rel_path_for
from sandbox_mcp.pptx_templates.part_names import next_shape_id as _next_pptx_shape_id
from sandbox_mcp.pptx_templates.part_names import (
    normalize_template_content_types as _normalize_pptx_template_cts,
)
from sandbox_mcp.pptx_templates.theme_writing import update_pptx_theme_part as _update_pptx_theme_part


def _finish_edited_deck(
    provenance: DeliverableProvenance | None,
    title: str | None,
    parts,
    theme_updated,
    applied: list[dict[str, Any]],
    mut_warnings: list[str],
    touched_slide_parts: set[str],
    audit_all_slides,
) -> tuple[bytes, dict[str, Any]]:
    raw_bytes = _write_zip_parts(parts)
    if len(raw_bytes) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(
            f"mutated presentation ({len(raw_bytes)} bytes) exceeds maximum Office package size "
            f"({MAX_OFFICE_INPUT_BYTES} bytes); reduce attached image count or resolution"
        )
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template="mutated_pptx",
        processor="extend-hq/extend-slides",
        remove_custom_props={"ConclaveDeckTheme"} if theme_updated else None,
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    if audit_all_slides:
        qa_slide_indices: list[int] | None = None
    else:
        final_ordered = [sp for _, _, sp in _pptx_ordered_slide_parts(parts)]
        qa_slide_indices = [i for i, sp in enumerate(final_ordered) if sp in touched_slide_parts]
    qa_report = _safe_audit_pptx_layout(parts, slide_indices=qa_slide_indices)
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "operations_applied": applied,
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        "qa": qa_report,
        "warnings": [*(verified.get("warnings") or []), *mut_warnings, *_qa_high_warnings(qa_report)][:50],
    }


def mutate_pptx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
    pack_template_bytes: bytes | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate a `.pptx` deck with `lxml` namespace preservation (C2), run-level splicing (H6),
    clean `delete_slide` pruning (M2), proper `notesMaster`/notesSlide management (M3),
    MIP preservation (H5), and macro/OLE stripping (M6)."""
    validate_office_input_bounds(data)
    operations = [_OpSpec(i, spec) for i, spec in enumerate(operations)]
    fmt = extend_slides.detect_format(data)
    if fmt != "pptx":
        raise ValueError("in-place mutation requires OOXML .pptx")
    extend_slides.parse_bundle(data, {"includeNotes": True})

    parts = _read_zip_parts(data)
    _normalize_pptx_template_cts(parts)
    deck_cat = _inspect_pptx_template(parts)
    saved_theme = _load_saved_pptx_theme(parts, deck_cat)
    pack_icon_ctx: _PptxPackIconContext | None = None
    if pack_template_bytes is not None:
        validate_office_input_bounds(pack_template_bytes)
        if pack_template_bytes[:4] != b"PK\x03\x04":
            raise ValueError("slide pack template must be an OOXML .pptx or .potx file")
        pack_parts = _read_zip_parts(pack_template_bytes)
        _sanitize_ooxml_parts(pack_parts)
        _normalize_pptx_template_cts(pack_parts)
        pack_cat = _inspect_pptx_template(pack_parts)
        if pack_cat.icons:
            pack_icon_ctx = _PptxPackIconContext(src_parts=pack_parts, icons=list(pack_cat.icons))
    theme_updated = False
    watermark = provenance.watermark if provenance else ""
    applied: list[dict[str, Any]] = []
    mut_warnings: list[str] = []
    touched_slide_parts: set[str] = set()
    audit_all_slides = False

    for idx, op_spec in enumerate(operations):
        op = str(op_spec.get("op") or "").strip().lower()
        ordered = _pptx_ordered_slide_parts(parts)

        if op == "replace_text":
            find_s = str(op_spec["find"])
            repl_s = strip_xml_ctrl(op_spec["replace"])
            if not find_s:
                raise ValueError("replace_text requires non-empty find")
            s_filter = op_spec.get("slide_index")
            src_filter = str(op_spec["source_id"]) if op_spec.get("source_id") is not None else None
            include_masters = bool(op_spec.get("include_masters", False))
            target_parts = _slides_to_search(parts, ordered, s_filter, include_masters)
            hits = 0
            for spath in target_parts:
                root = _parse_xml(parts[spath])
                containers: list[LET._Element]
                if src_filter is not None:
                    containers = [
                        node
                        for node in (
                            root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame")
                        )
                        if (cnv := node.find(f".//{{{_NS_P}}}cNvPr")) is not None
                        and cnv.get("id") == src_filter
                    ]
                else:
                    containers = root.findall(f".//{{{_NS_P}}}sp") + root.findall(
                        f".//{{{_NS_P}}}graphicFrame"
                    )
                changed = False
                cached_neighbors: list[tuple[LET._Element, int, int, int]] | None = None
                for cont in containers:
                    snap_b = _shape_text_snapshot(cont) if cont.tag == f"{{{_NS_P}}}sp" else None
                    c_hits = 0
                    for p_el in cont.findall(f".//{{{_NS_A}}}p"):
                        if _splice_pptx_paragraph_replace(p_el, find_s, repl_s) > 0:
                            c_hits += 1
                            hits += 1
                            changed = True
                    if c_hits > 0 and snap_b is not None:
                        if cached_neighbors is None:
                            cached_neighbors = _collect_slide_text_boxes(root)
                        _autofit_edited_pptx_shape(
                            cont,
                            orig_paras=snap_b,
                            slide_root=root,
                            slide_w=deck_cat.slide_w,
                            slide_h=deck_cat.slide_h,
                            neighbor_boxes=cached_neighbors,
                        )
                if changed:
                    parts[spath] = _to_xml_bytes(root)
                    if spath.startswith("ppt/slides/"):
                        touched_slide_parts.add(spath)
                    else:
                        audit_all_slides = True
            applied.append({"index": idx, "op": op, "paragraphs_updated": hits})

        elif op == "update_shape_text":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            root = _parse_xml(parts[spath])
            src_id = str(op_spec["source_id"]) if op_spec.get("source_id") is not None else None
            sname = op_spec.get("shape_name")
            target_sp = None
            for sp in root.findall(f".//{{{_NS_P}}}sp"):
                cnv = sp.find(f".//{{{_NS_P}}}cNvPr")
                if cnv is None:
                    continue
                if src_id is not None and cnv.get("id") == src_id:
                    target_sp = sp
                    break
                if sname is not None and cnv.get("name") == str(sname):
                    target_sp = sp
                    break
            _set_shape_text(deck_cat, op_spec, root, target_sp)
            parts[spath] = _to_xml_bytes(root)
            touched_slide_parts.add(spath)
            applied.append(
                {"index": idx, "op": op, "slide_index": s_idx, "source_id": src_id, "shape_name": sname}
            )

        elif op == "update_table_cell":
            _apply_table_cells(parts, applied, touched_slide_parts, idx, op_spec, op, ordered)

        elif op == "set_speaker_notes":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            _write_notes_slide(parts, spath, str(op_spec.get("notes") or ""))
            applied.append({"index": idx, "op": op, "slide_index": s_idx})

        elif op == "add_slide":
            existing_media_nums = [
                int(m.group(1))
                for p in parts
                if (
                    m := re.fullmatch(
                        r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)",
                        p,
                        re.IGNORECASE,
                    )
                )
            ]
            use_tpl_layout, new_part = _add_slide_from_operation(
                title,
                parts,
                deck_cat,
                saved_theme,
                pack_icon_ctx,
                watermark,
                mut_warnings,
                op_spec,
                ordered,
                existing_media_nums,
            )
            if op_spec.get("notes"):
                _write_notes_slide(parts, new_part, str(op_spec["notes"]))
            touched_slide_parts.add(new_part)
            applied.append(
                {
                    "index": idx,
                    "op": op,
                    "slide_part": new_part,
                    **({"layout": use_tpl_layout.name} if use_tpl_layout is not None else {}),
                }
            )

        elif op == "duplicate_slide":
            _apply_duplicate_slide(
                parts, applied, mut_warnings, touched_slide_parts, idx, op_spec, op, ordered
            )

        elif op == "replace_image":
            _apply_replace_image(parts, applied, touched_slide_parts, idx, op_spec, op, ordered)

        elif op == "add_image":
            _apply_add_image(parts, deck_cat, applied, touched_slide_parts, idx, op_spec, op, ordered)

        elif op == "add_icon":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            icon_raw = str(op_spec.get("icon") or "").strip()
            matched_pack_ic = (
                _match_pptx_harvested_icon(pack_icon_ctx.icons, icon_raw)
                if pack_icon_ctx is not None and pack_icon_ctx.icons
                else None
            )
            canonical_ic = None if matched_pack_ic is not None else _resolve_pptx_icon_name(icon_raw)
            if matched_pack_ic is None and not canonical_ic:
                raise ValueError(f"unknown icon name: {icon_raw!r}")
            root = _parse_xml(parts[spath])
            sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
            if sp_tree is None:
                raise ValueError("malformed slide XML: missing spTree")
            deck_t = _resolve_pptx_theme(None, template_catalog=deck_cat, saved_theme=saved_theme)
            ic_color = str(
                op_spec.get("color") or ("scheme:accent1" if deck_t.use_scheme_clr else deck_t.accent)
            )
            x_emu = _safe_emu(
                op_spec.get("x_in"), 0.7, min_emu=0, max_emu=max(0, deck_cat.slide_w - 120_000), name="x_in"
            )
            y_emu = _safe_emu(
                op_spec.get("y_in"), 1.5, min_emu=0, max_emu=max(0, deck_cat.slide_h - 120_000), name="y_in"
            )
            max_sz = min(
                3_657_600, max(120_000, deck_cat.slide_w - x_emu), max(120_000, deck_cat.slide_h - y_emu)
            )
            sz_emu = _safe_emu(op_spec.get("size_in"), 0.55, min_emu=120_000, max_emu=max_sz, name="size_in")
            badge_fill = (
                str(op_spec.get("badge_color") or deck_t.accent_soft) if op_spec.get("badge", True) else None
            )

            class _MutSeq:
                def __init__(self, start: int) -> None:
                    self._n = start

                def next(self) -> int:
                    v = self._n
                    self._n += 1
                    return v

            mseq = _MutSeq(_next_pptx_shape_id(root))
            used_pack_ic = False
            if matched_pack_ic is not None and pack_icon_ctx is not None:
                s_rels_path = _pptx_rel_path_for(spath)
                s_rels_root = (
                    _parse_xml(parts[s_rels_path])
                    if s_rels_path in parts
                    else LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
                )
                used_rids = {rel.get("Id", "") for rel in s_rels_root.findall(f"{{{_NS_REL}}}Relationship")}

                def _alloc_mut_rid(_used: set[str] = used_rids) -> str:
                    n = 1
                    while f"rId{n}" in _used:
                        n += 1
                    rid = f"rId{n}"
                    _used.add(rid)
                    return rid

                existing_m_nums = [
                    int(m.group(1))
                    for p in parts
                    if (
                        m := re.fullmatch(
                            r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)",
                            p,
                            re.IGNORECASE,
                        )
                    )
                ]
                add_m: list[tuple[str, bytes]] = []
                add_mc = [max(existing_m_nums, default=0)]
                cloned_ic = _clone_pptx_harvested_icon(
                    pack_icon_ctx.src_parts,
                    matched_pack_ic,
                    x_emu=x_emu,
                    y_emu=y_emu,
                    w_emu=sz_emu,
                    h_emu=sz_emu,
                    next_shape_id_fn=mseq.next,
                    next_rel_id_fn=_alloc_mut_rid,
                    media_out=add_m,
                    media_counter=add_mc,
                    media_cache=pack_icon_ctx.media_cache,
                )
                if cloned_ic is not None:
                    _insert_cloned_icon(parts, sp_tree, s_rels_path, s_rels_root, add_m, cloned_ic)
                    parts[spath] = _to_xml_bytes(root)
                    if matched_pack_ic.icon_id not in pack_icon_ctx.used_icons:
                        pack_icon_ctx.used_icons.append(matched_pack_ic.icon_id)
                    touched_slide_parts.add(spath)
                    applied.append(
                        {
                            "index": idx,
                            "op": op,
                            "slide_index": s_idx,
                            "icon": matched_pack_ic.icon_id,
                            "icon_source": "slide_pack",
                        }
                    )
                    used_pack_ic = True

            if not used_pack_ic:
                if not canonical_ic:
                    canonical_ic = _resolve_pptx_icon_name(icon_raw)
                if not canonical_ic:
                    raise ValueError(f"unknown icon name: {icon_raw!r}")
                if icon_raw.lower().startswith(("pack:", "corp:", "brand:", "template:")):
                    msg = f"slide pack icon {icon_raw!r} was not found in the active slide pack; fell back to built-in icon {canonical_ic!r}"
                    if msg not in mut_warnings:
                        mut_warnings.append(msg)
                ic_shapes = _render_pptx_icon_shapes(
                    mseq,
                    canonical_ic,
                    x_emu,
                    y_emu,
                    sz_emu,
                    color=ic_color,
                    badge_fill=badge_fill,
                    badge_shape=str(op_spec.get("badge_shape") or "roundRect"),
                    name_prefix=str(op_spec.get("name") or "Icon"),
                )
                for sxml in ic_shapes:
                    wrapped = sxml.replace(
                        "<p:sp>",
                        f'<p:sp xmlns:p="{_NS_P}" xmlns:a="{_NS_A}" xmlns:r="{_NS_OREL}">',
                        1,
                    )
                    _insert_into_sp_tree(sp_tree, _parse_xml(wrapped.encode()))
                parts[spath] = _to_xml_bytes(root)
                touched_slide_parts.add(spath)
                applied.append({"index": idx, "op": op, "slide_index": s_idx, "icon": canonical_ic})

        elif op == "update_theme":
            tpart = _update_pptx_theme_part(
                parts,
                colors=op_spec.get("colors") if isinstance(op_spec.get("colors"), dict) else None,
                heading_font=str(op_spec["heading_font"]) if op_spec.get("heading_font") else None,
                body_font=str(op_spec["body_font"]) if op_spec.get("body_font") else None,
                theme_name=str(op_spec["theme_name"]) if op_spec.get("theme_name") else None,
            )
            deck_cat = _inspect_pptx_template(parts)
            saved_theme = None
            theme_updated = True
            audit_all_slides = True
            applied.append({"index": idx, "op": op, "theme_part": tpart})

        else:
            audit_all_slides = _apply_delete_slide(
                parts, applied, touched_slide_parts, audit_all_slides, idx, op_spec, op, ordered
            )

    return _finish_edited_deck(
        provenance, title, parts, theme_updated, applied, mut_warnings, touched_slide_parts, audit_all_slides
    )
