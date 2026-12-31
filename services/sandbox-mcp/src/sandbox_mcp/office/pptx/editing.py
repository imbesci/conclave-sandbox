from __future__ import annotations

import posixpath
import re
from typing import Any

import extend_slides
from lxml import etree as LET

from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.pptx.assets import _make_slide_image_asset
from sandbox_mcp.office.pptx.creating import _build_content_slide
from sandbox_mcp.office.pptx.inline_edits import _apply_inline_slide_edits
from sandbox_mcp.office.pptx.layout_checks import _qa_high_warnings, _safe_audit_pptx_layout
from sandbox_mcp.office.pptx.media import _REL_IMAGE, _ensure_pptx_media_content_types
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.pictures import _add_slide_picture, _clone_edit_warnings, _replace_slide_picture
from sandbox_mcp.office.pptx.removing import _remove_slide_and_prune
from sandbox_mcp.office.pptx.shape_text import (
    _autofit_edited_pptx_shape,
    _collect_slide_text_boxes,
    _shape_text_snapshot,
)
from sandbox_mcp.office.pptx.slide_parts import _insert_into_sp_tree, _pick_layout_for_section, _safe_emu
from sandbox_mcp.office.pptx.templates import _load_saved_pptx_theme
from sandbox_mcp.office.pptx.text_edits import (
    _extract_op_image_bytes,
    _pptx_ordered_slide_parts,
    _pptx_replace_txbody,
    _splice_pptx_paragraph_replace,
)
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.xlsx.editing import _OpSpec
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_A, _NS_OREL, _NS_P, _NS_REL, _REL_SLIDE_LAYOUT
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide as _build_pptx_divider_slide
from sandbox_mcp.pptx_builder.icons import PackIconContext as _PptxPackIconContext
from sandbox_mcp.pptx_builder.sections import _normalize_section as _normalize_pptx_section
from sandbox_mcp.pptx_builder.template_cover import (
    build_template_divider_slide as _build_pptx_tpl_divider_slide,
)
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme as _resolve_pptx_theme
from sandbox_mcp.pptx_icons.names import resolve_icon_name as _resolve_pptx_icon_name
from sandbox_mcp.pptx_icons.rendering import render_icon_shapes as _render_pptx_icon_shapes
from sandbox_mcp.pptx_templates.icon_cloning import clone_harvested_icon_xml as _clone_pptx_harvested_icon
from sandbox_mcp.pptx_templates.icon_search import match_harvested_icon as _match_pptx_harvested_icon
from sandbox_mcp.pptx_templates.inspecting import _remove_section_lst as _remove_pptx_section_lst
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template as _inspect_pptx_template
from sandbox_mcp.pptx_templates.layouts import LayoutSpec as _PptxLayoutSpec
from sandbox_mcp.pptx_templates.package_paths import _rel_path_for as _pptx_rel_path_for
from sandbox_mcp.pptx_templates.package_paths import _resolve_target as _pptx_resolve_target
from sandbox_mcp.pptx_templates.part_names import next_shape_id as _next_pptx_shape_id
from sandbox_mcp.pptx_templates.part_names import (
    normalize_template_content_types as _normalize_pptx_template_cts,
)
from sandbox_mcp.pptx_templates.slide_cloning import clone_pptx_slide as _clone_pptx_slide
from sandbox_mcp.pptx_templates.slide_cloning import register_new_slide as _register_pptx_slide
from sandbox_mcp.pptx_templates.theme_writing import update_pptx_theme_part as _update_pptx_theme_part


def _slides_to_search(parts, ordered, s_filter, include_masters):
    if s_filter is not None:
        si = int(s_filter)
        if si < 0 or si >= len(ordered):
            raise ValueError("slide_index out of range")
        target_parts = [ordered[si][2]]
    else:
        target_parts = [sp for _, _, sp in ordered]
        if include_masters:
            target_parts.extend(
                sorted(
                    p
                    for p in parts
                    if re.fullmatch(r"ppt/(?:slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml", p)
                )
            )
    return target_parts


def _apply_table_cells(
    parts, applied: list[dict[str, Any]], touched_slide_parts: set[str], idx, op_spec, op, ordered
) -> None:
    s_idx = int(op_spec["slide_index"])
    if s_idx < 0 or s_idx >= len(ordered):
        raise ValueError("slide_index out of range")
    _, _, spath = ordered[s_idx]
    root = _parse_xml(parts[spath])
    tbls = root.findall(f".//{{{_NS_A}}}tbl")
    t_idx = int(op_spec.get("table_index", 0))
    if t_idx < 0 or t_idx >= len(tbls):
        raise ValueError("table_index out of range")
    trs = tbls[t_idx].findall(f"{{{_NS_A}}}tr")
    row_i, col_i = int(op_spec["row"]), int(op_spec["col"])
    if row_i < 0 or row_i >= len(trs):
        raise ValueError("table row out of range")
    tcs = trs[row_i].findall(f"{{{_NS_A}}}tc")
    if col_i < 0 or col_i >= len(tcs):
        raise ValueError("table col out of range")
    tc = tcs[col_i]
    txbody = tc.find(f"{{{_NS_A}}}txBody")
    if txbody is None:
        txbody = LET.Element(f"{{{_NS_A}}}txBody")
        tc.insert(0, txbody)
    _pptx_replace_txbody(txbody, [str(op_spec["text"])])
    parts[spath] = _to_xml_bytes(root)
    touched_slide_parts.add(spath)
    applied.append({"index": idx, "op": op, "slide_index": s_idx, "row": row_i, "col": col_i})


def _add_slide_from_operation(
    title: str | None,
    parts,
    deck_cat,
    saved_theme,
    pack_icon_ctx: _PptxPackIconContext | None,
    watermark,
    mut_warnings: list[str],
    op_spec,
    ordered,
    existing_media_nums,
):
    add_media: list[tuple[str, bytes]] = []
    add_counter = [max(existing_media_nums, default=0)]
    raw_img_b = _extract_op_image_bytes(op_spec, "add_slide")
    s_img = _make_slide_image_asset(
        raw_img_b, op_spec.get("image") if isinstance(op_spec.get("image"), dict) else None
    )
    norm_op = _normalize_pptx_section(dict(op_spec))

    use_tpl_layout: _PptxLayoutSpec | None = None
    has_explicit_layout = (
        op_spec.get("layout") is not None
        or op_spec.get("layout_name") is not None
        or op_spec.get("layout_index") is not None
    )
    if (has_explicit_layout and norm_op["layout_low"] != "section") or (
        deck_cat.styling_mode == "theme_master" and any(l.placeholders for l in deck_cat.layouts)
    ):
        if norm_op["layout_low"] == "section":
            use_tpl_layout = deck_cat.pick_layout(
                name_or_role=norm_op["layout"],
                prefer_roles=("section", "cover", "title_only", "blank"),
            )
        else:
            use_tpl_layout = _pick_layout_for_section(
                deck_cat, norm_op, has_image=(s_img is not None), warnings=mut_warnings
            )

    if norm_op["layout_low"] == "section":
        div_theme = _resolve_pptx_theme(
            op_spec.get("theme"),
            brand=op_spec.get("brand") if isinstance(op_spec.get("brand"), dict) else None,
            template_catalog=deck_cat,
            saved_theme=saved_theme,
        )
        sec_num = int(op_spec.get("section_num", 1))
        if use_tpl_layout is not None:
            new_xml, extra_img_rels = _build_pptx_tpl_divider_slide(
                layout=use_tpl_layout,
                section_num=sec_num,
                heading=norm_op["heading"],
                subtitle=norm_op["subtitle"] or norm_op["text"],
                watermark=watermark,
                theme=div_theme,
            )
        else:
            new_xml, extra_img_rels = _build_pptx_divider_slide(
                section_num=sec_num,
                heading=norm_op["heading"],
                subtitle=norm_op["subtitle"] or norm_op["text"],
                watermark=watermark,
                theme=div_theme,
            )
    else:
        new_xml, extra_img_rels = _build_content_slide(
            heading=str(op_spec.get("heading") or op_spec.get("title") or "New Slide"),
            text=op_spec.get("text"),
            bullets=list(op_spec.get("bullets") or []) if op_spec.get("bullets") is not None else None,
            table=op_spec.get("table"),
            watermark=watermark,
            section=dict(op_spec),
            deck_title=title or "",
            slide_num=len(ordered) + 1,
            total_slides=len(ordered) + 1,
            theme_name=op_spec.get("theme"),
            brand=op_spec.get("brand") if isinstance(op_spec.get("brand"), dict) else None,
            template_catalog=deck_cat,
            template_layout=use_tpl_layout,
            saved_theme=saved_theme,
            slide_image=s_img,
            media_out=add_media,
            media_counter=add_counter,
            pack_icon_ctx=pack_icon_ctx,
            warnings=mut_warnings,
        )
    for m_path, m_bytes in add_media:
        parts[m_path] = m_bytes
    _ensure_pptx_media_content_types(parts)

    if use_tpl_layout is not None:
        layout_part = use_tpl_layout.part
    else:
        layout_part = "ppt/slideLayouts/slideLayout1.xml"
        if ordered:
            first_rels_path = f"ppt/slides/_rels/{posixpath.basename(ordered[0][2])}.rels"
            if first_rels_path in parts:
                for rel in _parse_xml(parts[first_rels_path]).findall(f"{{{_NS_REL}}}Relationship"):
                    if rel.get("Type") == _REL_SLIDE_LAYOUT and rel.get("Target"):
                        resolved_lp = _pptx_resolve_target(ordered[0][2], rel.get("Target", ""))
                        if resolved_lp and resolved_lp in parts:
                            layout_part = resolved_lp
                        break

    insert_at = op_spec.get("insert_at")
    new_part, _ = _register_pptx_slide(
        parts,
        new_xml.encode(),
        layout_part=layout_part,
        extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in extra_img_rels],
        insert_at=int(insert_at) if insert_at is not None else None,
    )
    return use_tpl_layout, new_part


def _apply_duplicate_slide(
    parts,
    applied: list[dict[str, Any]],
    mut_warnings: list[str],
    touched_slide_parts: set[str],
    idx,
    op_spec,
    op,
    ordered,
) -> None:
    s_idx = int(op_spec["slide_index"])
    if s_idx < 0 or s_idx >= len(ordered):
        raise ValueError("slide_index out of range")
    _, _, src_spath = ordered[s_idx]
    ins = op_spec.get("insert_at")
    copy_notes = bool(op_spec.get("copy_notes", op_spec.get("notes") is None))
    new_part, _ = _clone_pptx_slide(
        parts,
        src_spath,
        insert_at=int(ins) if ins is not None else (s_idx + 1),
        copy_notes=copy_notes,
        preserve_slide_links=True,
    )
    raw_img_b = _extract_op_image_bytes(op_spec, "duplicate_slide")
    edit_report = _apply_inline_slide_edits(
        parts,
        new_part,
        replacements=op_spec.get("replacements"),
        shape_updates=op_spec.get("shape_updates"),
        table_updates=op_spec.get("table_updates"),
        replace_image_bytes=raw_img_b,
    )
    mut_warnings.extend(_clone_edit_warnings(f"op {idx} (duplicate_slide={s_idx})", edit_report))
    if op_spec.get("notes") is not None:
        _write_notes_slide(parts, new_part, str(op_spec["notes"]))
    touched_slide_parts.add(new_part)
    applied.append(
        {
            "index": idx,
            "op": op,
            "source_slide_index": s_idx,
            "slide_part": new_part,
            "edits": edit_report,
        }
    )


def _apply_replace_image(
    parts, applied: list[dict[str, Any]], touched_slide_parts: set[str], idx, op_spec, op, ordered
) -> None:
    s_idx = int(op_spec["slide_index"])
    if s_idx < 0 or s_idx >= len(ordered):
        raise ValueError("slide_index out of range")
    _, _, spath = ordered[s_idx]
    raw_img_b = _extract_op_image_bytes(op_spec, "replace_image", required=True)
    assert raw_img_b is not None
    media_p = _replace_slide_picture(
        parts,
        spath,
        raw_img_b,
        source_id=str(op_spec["source_id"]) if op_spec.get("source_id") is not None else None,
        shape_name=str(op_spec["shape_name"]) if op_spec.get("shape_name") is not None else None,
        image_index=int(op_spec["image_index"]) if op_spec.get("image_index") is not None else None,
    )
    touched_slide_parts.add(spath)
    applied.append({"index": idx, "op": op, "slide_index": s_idx, "media_part": media_p})


def _apply_add_image(
    parts, deck_cat, applied: list[dict[str, Any]], touched_slide_parts: set[str], idx, op_spec, op, ordered
) -> None:
    s_idx = int(op_spec["slide_index"])
    if s_idx < 0 or s_idx >= len(ordered):
        raise ValueError("slide_index out of range")
    _, _, spath = ordered[s_idx]
    raw_img_b = _extract_op_image_bytes(op_spec, "add_image", required=True)
    assert raw_img_b is not None
    x_emu = _safe_emu(
        op_spec.get("x_in"), 0.7, min_emu=0, max_emu=max(0, deck_cat.slide_w - 91_440), name="x_in"
    )
    y_emu = _safe_emu(
        op_spec.get("y_in"), 1.5, min_emu=0, max_emu=max(0, deck_cat.slide_h - 91_440), name="y_in"
    )
    w_emu = _safe_emu(
        op_spec.get("width_in"),
        4.5,
        min_emu=91_440,
        max_emu=max(91_440, deck_cat.slide_w - x_emu),
        name="width_in",
    )
    h_emu = _safe_emu(
        op_spec.get("height_in"),
        3.5,
        min_emu=91_440,
        max_emu=max(91_440, deck_cat.slide_h - y_emu),
        name="height_in",
    )
    media_p = _add_slide_picture(
        parts,
        spath,
        raw_img_b,
        x_emu=x_emu,
        y_emu=y_emu,
        w_emu=w_emu,
        h_emu=h_emu,
        fit=str(op_spec.get("fit") or "contain"),
        name=str(op_spec.get("name") or "Image"),
    )
    touched_slide_parts.add(spath)
    applied.append({"index": idx, "op": op, "slide_index": s_idx, "media_part": media_p})


def _apply_delete_slide(
    parts,
    applied: list[dict[str, Any]],
    touched_slide_parts: set[str],
    audit_all_slides,
    idx,
    op_spec,
    op,
    ordered,
):
    if op == "delete_slide":
        s_idx = int(op_spec["slide_index"])
        if s_idx < 0 or s_idx >= len(ordered):
            raise ValueError("slide_index out of range")
        if len(ordered) <= 1:
            raise ValueError("cannot delete the last remaining slide")
        sid, rid, spath = ordered[s_idx]
        _remove_slide_and_prune(parts, sid, rid, spath)
        touched_slide_parts.discard(spath)
        applied.append({"index": idx, "op": op, "deleted_slide_index": s_idx})

    elif op == "reorder_slides":
        new_order = [int(i) for i in op_spec["order"]]
        if sorted(new_order) != list(range(len(ordered))):
            raise ValueError("reorder_slides order must be a permutation of 0..slide_count-1")
        pres_root = _parse_xml(parts["ppt/presentation.xml"])
        sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
        if sld_lst is not None:
            els = list(sld_lst.findall(f"{{{_NS_P}}}sldId"))
            for el in els:
                sld_lst.remove(el)
            for i in new_order:
                sld_lst.append(els[i])
        _remove_pptx_section_lst(pres_root)
        parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
        audit_all_slides = True
        applied.append({"index": idx, "op": op, "order": new_order})

    else:
        raise ValueError(
            f"unsupported PowerPoint mutation op: {op}. Supported ops: "
            "replace_text, update_shape_text, update_table_cell, set_speaker_notes, "
            "add_slide, duplicate_slide, delete_slide, reorder_slides, "
            "replace_image, add_image, add_icon, update_theme"
        )
    return audit_all_slides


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
            if target_sp is None:
                raise ValueError("target shape not found on slide")
            snap_b = _shape_text_snapshot(target_sp)
            txbody = target_sp.find(f"{{{_NS_P}}}txBody")
            if txbody is None:
                txbody = LET.Element(f"{{{_NS_P}}}txBody")
                ext_lst = target_sp.find(f"{{{_NS_P}}}extLst")
                if ext_lst is not None:
                    target_sp.insert(target_sp.index(ext_lst), txbody)
                else:
                    target_sp.append(txbody)
            if "paragraphs" in op_spec and isinstance(op_spec["paragraphs"], list):
                paras = [str(x) for x in op_spec["paragraphs"]]
            else:
                paras = str(op_spec.get("text") or "").splitlines() or [""]
            _pptx_replace_txbody(txbody, paras)
            _autofit_edited_pptx_shape(
                target_sp,
                orig_paras=snap_b,
                slide_root=root,
                slide_w=deck_cat.slide_w,
                slide_h=deck_cat.slide_h,
            )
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
                    ic_xml_str, added_rels = cloned_ic
                    for mp, mb in add_m:
                        parts[mp] = mb
                    for new_rid, rel_tgt in added_rels:
                        LET.SubElement(
                            s_rels_root,
                            f"{{{_NS_REL}}}Relationship",
                            {"Id": new_rid, "Type": _REL_IMAGE, "Target": rel_tgt},
                        )
                    if added_rels:
                        parts[s_rels_path] = _to_xml_bytes(s_rels_root)
                        _ensure_pptx_media_content_types(parts)
                    _insert_into_sp_tree(sp_tree, _parse_xml(ic_xml_str.encode()))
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
