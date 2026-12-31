from __future__ import annotations

from typing import Any

import extend_pages
from lxml import etree as LET

from sandbox_mcp.office.docx.elements import _DOCX_STYLES_XML, _make_docx_paragraph, _make_docx_table, _w_el
from sandbox_mcp.office.docx.inspecting import _docx_body_blocks
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import canonicalize_ooxml_zip
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, strip_xml_ctrl
from sandbox_mcp.office.xml_names import (
    _CT_WORD_COMMENTS,
    _CT_WORD_MAIN,
    _NS_OREL,
    _NS_REL,
    _NS_W,
    _REL_COMMENTS,
)
from sandbox_mcp.office.zip_files.parts import _write_zip_parts
from sandbox_mcp.office.zip_files.properties import _ensure_content_type_override, _ensure_relationship


def _add_word_comment_to_parts(
    parts: dict[str, bytes],
    target_p: LET._Element,
    comment_text: str,
    author: str,
    date_iso: str,
) -> int:
    comments_part = "word/comments.xml"
    if comments_part in parts:
        c_root = _parse_xml(parts[comments_part])
        existing_ids = [
            int(c.get(f"{{{_NS_W}}}id", "0"))
            for c in c_root.findall(f"{{{_NS_W}}}comment")
            if str(c.get(f"{{{_NS_W}}}id", "")).isdigit()
        ]
        cid = (max(existing_ids) + 1) if existing_ids else 0
    else:
        c_root = LET.Element(f"{{{_NS_W}}}comments", nsmap={"w": _NS_W})
        cid = 0
        if "[Content_Types].xml" in parts:
            parts["[Content_Types].xml"] = _ensure_content_type_override(
                parts["[Content_Types].xml"], "/word/comments.xml", _CT_WORD_COMMENTS
            )
        rels_path = "word/_rels/document.xml.rels"
        if rels_path not in parts:
            parts[rels_path] = _to_xml_bytes(
                LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
            )
        parts[rels_path], _ = _ensure_relationship(parts[rels_path], _REL_COMMENTS, "comments.xml")

    c_el = LET.SubElement(
        c_root,
        f"{{{_NS_W}}}comment",
        {
            f"{{{_NS_W}}}id": str(cid),
            f"{{{_NS_W}}}author": strip_xml_ctrl(author),
            f"{{{_NS_W}}}date": strip_xml_ctrl(date_iso),
        },
    )
    c_el.append(_make_docx_paragraph(comment_text))
    parts[comments_part] = _to_xml_bytes(c_root)

    insert_pos = 1 if (len(target_p) > 0 and target_p[0].tag == f"{{{_NS_W}}}pPr") else 0
    target_p.insert(insert_pos, _w_el("commentRangeStart", {f"{{{_NS_W}}}id": str(cid)}))
    target_p.append(_w_el("commentRangeEnd", {f"{{{_NS_W}}}id": str(cid)}))
    ref_run = _w_el("r")
    LET.SubElement(ref_run, f"{{{_NS_W}}}commentReference", {f"{{{_NS_W}}}id": str(cid)})
    target_p.append(ref_run)
    return cid


def _build_package_parts(
    comments: list[dict[str, Any]] | None, provenance: DeliverableProvenance, body
) -> dict[str, bytes]:
    body.append(_make_docx_paragraph("Conclave Data Provenance & Audit Trail", style="Heading1"))
    prov_table_rows = [
        ["Space ID", provenance.space_id],
        ["Epoch", str(provenance.epoch)],
        ["Task ID", provenance.task_id],
        ["Root Task ID", provenance.root_task_id],
        ["Office Processor", "Extend-HQ extend-pages"],
        ["Generated At (UTC)", provenance.generated_at],
        ["Verified Sources", ", ".join(provenance.sources) or "workspace-derived"],
    ]
    body.append(_make_docx_table(["Field", "Value"], prov_table_rows))

    sect_pr = LET.SubElement(body, f"{{{_NS_W}}}sectPr")
    LET.SubElement(
        sect_pr, f"{{{_NS_W}}}footerReference", {f"{{{_NS_W}}}type": "default", f"{{{_NS_OREL}}}id": "rId2"}
    )
    LET.SubElement(sect_pr, f"{{{_NS_W}}}pgSz", {f"{{{_NS_W}}}w": "12240", f"{{{_NS_W}}}h": "15840"})
    LET.SubElement(
        sect_pr,
        f"{{{_NS_W}}}pgMar",
        {
            f"{{{_NS_W}}}top": "1440",
            f"{{{_NS_W}}}right": "1440",
            f"{{{_NS_W}}}bottom": "1440",
            f"{{{_NS_W}}}left": "1440",
        },
    )

    ftr = LET.Element(f"{{{_NS_W}}}ftr", nsmap={"w": _NS_W})
    ftr.append(_make_docx_paragraph(provenance.watermark, italic=True, color_hex="5A6475", size_half_pts=16))

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'<Override PartName="/word/document.xml" ContentType="{_CT_WORD_MAIN}"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        "</Relationships>"
    )

    parts: dict[str, bytes] = {
        "[Content_Types].xml": content_types.encode(),
        "_rels/.rels": root_rels.encode(),
        "word/_rels/document.xml.rels": doc_rels.encode(),
        "word/styles.xml": _DOCX_STYLES_XML.encode(),
        "word/footer1.xml": _to_xml_bytes(ftr),
    }
    if comments:
        paragraphs = [el for el in _docx_body_blocks(body) if el.tag == f"{{{_NS_W}}}p"]
        for c in comments:
            p_idx = int(c.get("paragraph_index", 0))
            if 0 <= p_idx < len(paragraphs):
                _add_word_comment_to_parts(
                    parts,
                    paragraphs[p_idx],
                    str(c.get("text") or ""),
                    str(c.get("author") or "Conclave Agent"),
                    provenance.generated_at,
                )
    return parts


def create_docx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    comments: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "memo_docx",
) -> tuple[bytes, dict[str, Any]]:
    """Create a styled, provenance-watermarked `.docx` verified round-trip via Extend-HQ `extend_pages`."""
    doc = LET.Element(f"{{{_NS_W}}}document", nsmap={"w": _NS_W, "r": _NS_OREL})
    body = LET.SubElement(doc, f"{{{_NS_W}}}body")

    body.append(_make_docx_paragraph(title, style="Title"))
    body.append(_make_docx_paragraph(subtitle or "Conclave Verified Memorandum", style="Subtitle"))
    body.append(_make_docx_paragraph(provenance.watermark, style="Watermark"))

    for sec in sections or [
        {"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}
    ]:
        heading = str(sec.get("heading") or "Section")
        level = int(sec.get("level", 1))
        body.append(_make_docx_paragraph(heading, style="Heading2" if level >= 2 else "Heading1"))
        if sec.get("text"):
            body.append(_make_docx_paragraph(str(sec["text"]), style="Normal"))
        for b in sec.get("bullets") or []:
            body.append(_make_docx_paragraph(f"• {b}", style="ListBullet"))

    for tbl in tables or []:
        if tbl.get("name"):
            body.append(_make_docx_paragraph(str(tbl["name"]), style="Heading2"))
        cols = [str(c) for c in (tbl.get("columns") or [])]
        rows = list(tbl.get("rows") or [])
        if cols:
            body.append(_make_docx_table(cols, rows))

    parts = _build_package_parts(comments, provenance, body)

    parts["word/document.xml"] = _to_xml_bytes(doc)
    raw_bytes = _write_zip_parts(parts)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template=template,
        processor="extend-hq/extend-pages",
    )
    verified = extend_pages.parse_bundle(final_bytes, {"includeRevisions": True})
    return final_bytes, {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "block_count": len(verified.get("blocks") or []),
        "comment_count": len(verified.get("comments") or []),
        "warnings": verified.get("warnings") or [],
    }
