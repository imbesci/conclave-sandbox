from __future__ import annotations

import posixpath
import re
from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.pptx.assets import _make_slide_image_asset
from sandbox_mcp.office.pptx.inline_edits import _apply_inline_slide_edits
from sandbox_mcp.office.pptx.media import _REL_IMAGE, _ensure_pptx_media_content_types
from sandbox_mcp.office.pptx.notes import _write_notes_slide
from sandbox_mcp.office.pptx.pictures import _add_slide_picture, _clone_edit_warnings, _replace_slide_picture
from sandbox_mcp.office.pptx.removing import _remove_slide_and_prune
from sandbox_mcp.office.pptx.shape_text import _autofit_edited_pptx_shape, _shape_text_snapshot
from sandbox_mcp.office.pptx.slide_parts import _insert_into_sp_tree, _pick_layout_for_section, _safe_emu
from sandbox_mcp.office.pptx.template_decks import _build_content_slide
from sandbox_mcp.office.pptx.text_edits import _extract_op_image_bytes, _pptx_replace_txbody
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import _NS_A, _NS_P, _NS_REL, _REL_SLIDE_LAYOUT
from sandbox_mcp.pptx_builder.divider_slide import build_section_divider_slide as _build_pptx_divider_slide
from sandbox_mcp.pptx_builder.icons import PackIconContext as _PptxPackIconContext
from sandbox_mcp.pptx_builder.sections import _normalize_section as _normalize_pptx_section
from sandbox_mcp.pptx_builder.template_cover import (
    build_template_divider_slide as _build_pptx_tpl_divider_slide,
)
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme as _resolve_pptx_theme
from sandbox_mcp.pptx_templates.layouts import LayoutSpec as _PptxLayoutSpec
from sandbox_mcp.pptx_templates.package_paths import _resolve_target as _pptx_resolve_target
from sandbox_mcp.pptx_templates.slide_cloning import clone_pptx_slide as _clone_pptx_slide
from sandbox_mcp.pptx_templates.slide_cloning import register_new_slide as _register_pptx_slide
from sandbox_mcp.pptx_templates.template_parts import _remove_section_lst as _remove_pptx_section_lst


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


def _set_shape_text(deck_cat, op_spec, root, target_sp) -> None:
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


def _insert_cloned_icon(
    parts, sp_tree, s_rels_path, s_rels_root, add_m: list[tuple[str, bytes]], cloned_ic
) -> None:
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
