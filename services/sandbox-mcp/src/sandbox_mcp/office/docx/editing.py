from __future__ import annotations

from typing import Any

import extend_pages
from lxml import etree as LET

from sandbox_mcp.office.docx.creating import _add_word_comment_to_parts
from sandbox_mcp.office.docx.elements import _make_docx_paragraph, _make_docx_table, _w_el
from sandbox_mcp.office.docx.inspecting import (
    _body_index_from_block_id,
    _docx_body_blocks,
    _verify_docx_block_match,
)
from sandbox_mcp.office.docx.paragraph_edits import (
    _insert_body_element,
    _replace_word_paragraph_full,
    _resolve_initial_docx_target,
    _splice_word_paragraph_replace,
    _splice_word_tracked_deletion,
)
from sandbox_mcp.office.operation_spec import OpSpec
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_W, _NS_XML
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts


def _resolve_targets(
    operations: list[dict[str, Any]], block_id_map, body_idx_map, body
) -> list[tuple[int | None, LET._Element | None, tuple[LET._Element, bool] | None]]:
    initial_blocks = _docx_body_blocks(body)
    initial_tables = [el for el in initial_blocks if el.tag == f"{{{_NS_W}}}tbl"]
    resolved_targets: list[tuple[int | None, LET._Element | None, tuple[LET._Element, bool] | None]] = []

    for op_spec in operations:
        op = str(op_spec.get("op") or "").strip().lower()
        target_idx: int | None = None
        target_el: LET._Element | None = None
        insert_anchor: tuple[LET._Element, bool] | None = None

        if op in (
            "update_paragraph",
            "delete_block",
            "add_tracked_insertion",
            "add_tracked_deletion",
            "add_comment",
        ):
            target_idx, target_el = _resolve_initial_docx_target(
                initial_blocks, op_spec, block_id_map, body_idx_map
            )
        elif op == "replace_text":
            if (
                op_spec.get("block_id")
                or op_spec.get("body_index") is not None
                or op_spec.get("paragraph_index") is not None
            ):
                target_idx, target_el = _resolve_initial_docx_target(
                    initial_blocks, op_spec, block_id_map, body_idx_map
                )
        elif op == "update_table_cell":
            if op_spec.get("block_id") or op_spec.get("body_index") is not None:
                target_idx, target_el = _resolve_initial_docx_target(
                    initial_blocks, op_spec, block_id_map, body_idx_map
                )
            else:
                t_idx = int(op_spec.get("table_index", 0))
                if t_idx < 0 or t_idx >= len(initial_tables):
                    raise ValueError("target table_index out of range")
                target_el = initial_tables[t_idx]
        elif op == "insert_paragraph":
            if op_spec.get("after_block_id"):
                bid = str(op_spec["after_block_id"])
                b_idx = _body_index_from_block_id(bid)
                if b_idx is None or b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("after_block_id not found")
                _verify_docx_block_match(initial_blocks[b_idx], block_id_map.get(bid))
                insert_anchor = (initial_blocks[b_idx], True)
            elif op_spec.get("before_block_id"):
                bid = str(op_spec["before_block_id"])
                b_idx = _body_index_from_block_id(bid)
                if b_idx is None or b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("before_block_id not found")
                _verify_docx_block_match(initial_blocks[b_idx], block_id_map.get(bid))
                insert_anchor = (initial_blocks[b_idx], False)
            elif op_spec.get("after_index") is not None:
                b_idx = int(op_spec["after_index"])
                if b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("after_index out of range")
                _verify_docx_block_match(initial_blocks[b_idx], body_idx_map.get(b_idx))
                insert_anchor = (initial_blocks[b_idx], True)
            elif op_spec.get("before_index") is not None:
                b_idx = int(op_spec["before_index"])
                if b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("before_index out of range")
                _verify_docx_block_match(initial_blocks[b_idx], body_idx_map.get(b_idx))
                insert_anchor = (initial_blocks[b_idx], False)
        resolved_targets.append((target_idx, target_el, insert_anchor))
    return resolved_targets


def _set_table_cell(op_spec, op, target_el: LET._Element | None, applied: list[dict[str, Any]], idx) -> None:
    if target_el is None or target_el.tag != f"{{{_NS_W}}}tbl":
        raise ValueError("update_table_cell target is not a table")
    trs = target_el.findall(f"{{{_NS_W}}}tr")
    row_i, col_i = int(op_spec["row"]), int(op_spec["col"])
    if row_i < 0 or row_i >= len(trs):
        raise ValueError("table row out of range")
    tcs = trs[row_i].findall(f"{{{_NS_W}}}tc")
    if col_i < 0 or col_i >= len(tcs):
        raise ValueError("table col out of range")
    tc = tcs[col_i]
    p = tc.find(f"{{{_NS_W}}}p")
    if p is None:
        tc.append(_make_docx_paragraph(str(op_spec["text"])))
    else:
        _replace_word_paragraph_full(p, str(op_spec["text"]))
    applied.append({"index": idx, "op": op, "row": row_i, "col": col_i})


def _apply_structural_operation(
    parts,
    body,
    op_spec,
    op,
    target_el: LET._Element | None,
    b_idx,
    date_iso,
    next_rev_id,
    applied: list[dict[str, Any]],
    idx,
):
    if op == "append_section":
        heading = str(op_spec.get("heading") or "Section")
        level = int(op_spec.get("level", 1))
        _insert_body_element(
            body, _make_docx_paragraph(heading, style="Heading2" if level >= 2 else "Heading1")
        )
        if op_spec.get("text"):
            _insert_body_element(body, _make_docx_paragraph(str(op_spec["text"]), style="Normal"))
        for b in op_spec.get("bullets") or []:
            _insert_body_element(body, _make_docx_paragraph(f"• {b}", style="ListBullet"))
        applied.append({"index": idx, "op": op, "heading": heading})

    elif op == "append_table":
        if op_spec.get("name"):
            _insert_body_element(body, _make_docx_paragraph(str(op_spec["name"]), style="Heading2"))
        cols = [str(c) for c in (op_spec.get("columns") or [])]
        rows = list(op_spec.get("rows") or [])
        _insert_body_element(body, _make_docx_table(cols, rows))
        applied.append({"index": idx, "op": op, "rows": len(rows)})

    elif op == "update_table_cell":
        _set_table_cell(op_spec, op, target_el, applied, idx)

    elif op == "add_tracked_insertion":
        if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
            raise ValueError("add_tracked_insertion requires a paragraph target")
        author = strip_xml_ctrl(op_spec.get("author") or "Conclave Agent")
        ins = _w_el(
            "ins",
            {
                f"{{{_NS_W}}}id": str(next_rev_id),
                f"{{{_NS_W}}}author": author,
                f"{{{_NS_W}}}date": date_iso,
            },
        )
        next_rev_id += 1
        r = LET.SubElement(ins, f"{{{_NS_W}}}r")
        t = LET.SubElement(r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
        t.text = strip_xml_ctrl(op_spec["text"])
        target_el.append(ins)
        applied.append({"index": idx, "op": op, "body_index": b_idx})

    elif op == "add_tracked_deletion":
        if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
            raise ValueError("add_tracked_deletion requires a paragraph target")
        find_s = str(op_spec.get("find") if op_spec.get("find") is not None else op_spec.get("text") or "")
        if not find_s:
            raise ValueError("add_tracked_deletion requires non-empty find")
        author = strip_xml_ctrl(op_spec.get("author") or "Conclave Agent")
        if not _splice_word_tracked_deletion(target_el, find_s, next_rev_id, author, date_iso):
            raise ValueError("tracked deletion target text not matched")
        next_rev_id += 1
        applied.append({"index": idx, "op": op, "body_index": b_idx})

    elif op == "add_comment":
        if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
            raise ValueError("add_comment requires a paragraph target")
        cid = _add_word_comment_to_parts(
            parts,
            target_el,
            str(op_spec["text"]),
            str(op_spec.get("author") or "Conclave Agent"),
            date_iso,
        )
        applied.append({"index": idx, "op": op, "body_index": b_idx, "comment_id": cid})
    else:
        raise ValueError(
            f"unsupported Word mutation op: {op}. Supported ops: "
            "replace_text, insert_paragraph, update_paragraph, delete_block, "
            "append_section, append_table, update_table_cell, "
            "add_tracked_insertion, add_tracked_deletion, add_comment"
        )
    return next_rev_id


def _finish_edited_document(
    provenance: DeliverableProvenance | None,
    title: str | None,
    parts,
    doc_root,
    applied: list[dict[str, Any]],
) -> tuple[bytes, dict[str, Any]]:
    parts["word/document.xml"] = _to_xml_bytes(doc_root)
    raw_bytes = _write_zip_parts(parts)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template="mutated_docx",
        processor="extend-hq/extend-pages",
    )
    verified = extend_pages.parse_bundle(final_bytes, {"includeRevisions": True})
    return final_bytes, {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "operations_applied": applied,
        "block_count": len(verified.get("blocks") or []),
        "comment_count": len(verified.get("comments") or []),
        "revision_count": len(verified.get("revisions") or []),
        "warnings": verified.get("warnings") or [],
    }


def mutate_docx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate a `.docx` document with `lxml` namespace preservation, `extend_pages`-matched pre-resolved
    targets + exact content verification (C2, C3, N2, Issue 4), run-level splicing (H6), MIP preservation (H5),
    and macro/OLE/DDE stripping (M6, N5)."""
    validate_office_input_bounds(data)
    operations = [OpSpec(i, spec) for i, spec in enumerate(operations)]
    initial_bundle = extend_pages.parse_bundle(data, {"includeRevisions": True})
    block_id_map = {
        str(b["id"]): b for b in (initial_bundle.get("blocks") or []) if isinstance(b, dict) and b.get("id")
    }
    body_idx_map = {
        bi: b for bid, b in block_id_map.items() if (bi := _body_index_from_block_id(bid)) is not None
    }
    parts = _read_zip_parts(data)
    if "word/document.xml" not in parts:
        raise ValueError("input is not an editable OOXML .docx package")

    doc_root = _parse_xml(parts["word/document.xml"])
    body = doc_root.find(f"{{{_NS_W}}}body")
    if body is None:
        raise ValueError("malformed .docx: missing w:body")

    resolved_targets = _resolve_targets(operations, block_id_map, body_idx_map, body)

    date_iso = provenance.generated_at if provenance else "2026-01-01T00:00:00Z"
    next_rev_id = 100
    for rev in doc_root.findall(f".//{{{_NS_W}}}ins") + doc_root.findall(f".//{{{_NS_W}}}del"):
        rid = rev.get(f"{{{_NS_W}}}id", "")
        if rid.isdigit():
            next_rev_id = max(next_rev_id, int(rid) + 1)

    removed_els: set[LET._Element] = set()
    applied: list[dict[str, Any]] = []

    for idx, (op_spec, (b_idx, target_el, insert_anchor)) in enumerate(
        zip(operations, resolved_targets, strict=True)
    ):
        op = str(op_spec.get("op") or "").strip().lower()
        if target_el is not None and target_el in removed_els:
            raise ValueError("target block was deleted by an earlier operation")

        if op == "replace_text":
            find_s = str(op_spec["find"])
            repl_s = strip_xml_ctrl(op_spec["replace"])
            if not find_s:
                raise ValueError("replace_text requires non-empty find")
            if target_el is not None:
                targets = (
                    [target_el] if target_el.tag == f"{{{_NS_W}}}p" else target_el.findall(f".//{{{_NS_W}}}p")
                )
            else:
                targets = body.findall(f".//{{{_NS_W}}}p")
            hits = 0
            for p in targets:
                if _splice_word_paragraph_replace(p, find_s, repl_s) > 0:
                    hits += 1
            applied.append({"index": idx, "op": op, "paragraphs_updated": hits})

        elif op == "update_paragraph":
            if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
                raise ValueError("update_paragraph requires a paragraph target")
            _replace_word_paragraph_full(target_el, str(op_spec["text"]))
            applied.append({"index": idx, "op": op, "body_index": b_idx})

        elif op in ("insert_paragraph", "append_paragraph"):
            style = str(op_spec.get("style") or "Normal")
            new_p = _make_docx_paragraph(str(op_spec["text"]), style=style)
            _insert_body_element(body, new_p, insert_anchor if op == "insert_paragraph" else None)
            applied.append({"index": idx, "op": op, "style": style})

        elif op == "delete_block":
            if target_el is None:
                raise ValueError("delete_block requires a valid target")
            parent = target_el.getparent()
            if parent is None:
                raise ValueError("target block already detached")
            parent.remove(target_el)
            removed_els.add(target_el)
            applied.append({"index": idx, "op": op, "removed_body_index": b_idx})

        else:
            next_rev_id = _apply_structural_operation(
                parts, body, op_spec, op, target_el, b_idx, date_iso, next_rev_id, applied, idx
            )

    return _finish_edited_document(provenance, title, parts, doc_root, applied)
