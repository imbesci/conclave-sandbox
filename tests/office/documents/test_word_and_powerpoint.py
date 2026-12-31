from __future__ import annotations

import io
import zipfile

import extend_pages
import extend_slides
from sandbox_mcp.office.any_format import inspect_office
from sandbox_mcp.office.docx.creating import create_docx
from sandbox_mcp.office.docx.editing import mutate_docx
from sandbox_mcp.office.docx.inspecting import inspect_docx
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx
from sandbox_mcp.office.pptx.inspecting import inspect_pptx
from sandbox_mcp.office.sanitizing.package import detect_office_family

from tests.office.documents.helpers import _prov


def test_word_create_inspect_mutate_revisions_comments_and_determinism():
    prov = _prov()
    sections = [
        {
            "heading": "Executive Summary",
            "text": "Northwind net exposure is $15.0M.",
            "bullets": ["Leverage 3.4x", "Headroom 4.5%"],
        },
        {"heading": "Recommendation", "bullets": ["Maintain current hold limit"]},
    ]
    tables = [
        {
            "name": "Facility Breakdown",
            "columns": ["Facility", "Commitment ($M)"],
            "rows": [["Term Loan A", "10.0"], ["Revolver", "5.0"]],
        }
    ]
    b1, m1 = create_docx(
        title="Northwind Credit Memo",
        subtitle="Investment Committee",
        sections=sections,
        tables=tables,
        comments=[{"author": "Ana", "text": "Verify Q4 covenant cushion", "paragraph_index": 3}],
        provenance=prov,
    )
    b2, _ = create_docx(
        title="Northwind Credit Memo",
        subtitle="Investment Committee",
        sections=sections,
        tables=tables,
        comments=[{"author": "Ana", "text": "Verify Q4 covenant cushion", "paragraph_index": 3}],
        provenance=prov,
    )
    assert b1 == b2, "H4: Word output must be byte-deterministic"
    assert m1["processor"] == "extend-hq/extend-pages"
    assert detect_office_family(b1) == "word"

    inspected = inspect_docx(b1, include_revisions=True, export_html=True)
    assert inspected["block_count"] >= 8
    assert inspected["file_custom_properties"]["ConclaveProcessor"] == "extend-hq/extend-pages"
    assert "Northwind Credit Memo" in inspected["exported_html"]

    target_blk = next(b for b in inspected["blocks"] if "Northwind net exposure" in b["content"])
    assert target_blk["id"].endswith(f"/body/{target_blk['body_index']}")

    mutated, m_mut = mutate_docx(
        b1,
        [
            {"op": "replace_text", "find": "$15.0M", "replace": "$16.5M", "block_id": target_blk["id"]},
            {
                "op": "add_tracked_insertion",
                "block_id": target_blk["id"],
                "text": " (revised post-close)",
                "author": "Ben",
            },
            {
                "op": "add_comment",
                "block_id": target_blk["id"],
                "text": "Updated per CFO call",
                "author": "Ben",
            },
            {"op": "update_table_cell", "table_index": 0, "row": 1, "col": 1, "text": "11.5"},
            {"op": "append_section", "heading": "Next Steps", "bullets": ["Re-run stress test"]},
        ],
        provenance=prov,
        title="Northwind Credit Memo v2",
    )
    assert m_mut["processor"] == "extend-hq/extend-pages"
    assert m_mut["revision_count"] >= 1

    reparsed = extend_pages.parse_bundle(mutated, {"includeRevisions": True})
    all_text = "\n".join(b.get("content", "") for b in reparsed["blocks"])
    assert "$16.5M" in all_text
    assert "Next Steps" in all_text
    assert len(reparsed.get("revisions") or []) >= 1
    with zipfile.ZipFile(io.BytesIO(mutated)) as zf:
        assert "word/comments.xml" in zf.namelist()
        assert "Updated per CFO call" in zf.read("word/comments.xml").decode("utf-8")


def test_powerpoint_create_inspect_mutate_and_determinism():
    prov = _prov()
    sections = [
        {
            "heading": "Executive Summary",
            "bullets": ["Net exposure $15.0M", "Covenant headroom 4.5%"],
            "notes": "Emphasize headroom trend",
        },
        {"heading": "Recommendation", "bullets": ["Maintain hold limit"]},
    ]
    tables = [
        {
            "name": "Facilities",
            "columns": ["Facility", "Amount ($M)"],
            "rows": [["Term Loan A", "10.0"], ["Revolver", "5.0"]],
        }
    ]
    b1, m1 = create_pptx(
        title="Northwind IC Deck",
        subtitle="Credit Committee",
        sections=sections,
        tables=tables,
        provenance=prov,
        include_provenance_slide=True,
    )
    b2, _ = create_pptx(
        title="Northwind IC Deck",
        subtitle="Credit Committee",
        sections=sections,
        tables=tables,
        provenance=prov,
        include_provenance_slide=True,
    )
    assert b1 == b2, "H4: PowerPoint output must be byte-deterministic"
    assert m1["processor"] == "extend-hq/extend-slides"
    assert m1["slide_count"] == 5
    assert detect_office_family(b1) == "powerpoint"

    inspected = inspect_pptx(b1, include_notes=True, export_html=True)
    assert inspected["format"] == "pptx"
    assert inspected["slide_count"] == 5
    assert inspected["file_custom_properties"]["ConclaveProcessor"] == "extend-hq/extend-slides"
    assert "Northwind IC Deck" in inspected["exported_html"]

    slide1_blocks = inspected["slides"][1]["blocks"]
    body_blk = next(b for b in slide1_blocks if "Net exposure" in b["content"])
    assert body_blk["source_id"] is not None

    mutated, m_mut = mutate_pptx(
        b1,
        [
            {
                "op": "replace_text",
                "find": "$15.0M",
                "replace": "$16.5M",
                "slide_index": 1,
                "source_id": body_blk["source_id"],
            },
            {
                "op": "update_table_cell",
                "slide_index": 3,
                "table_index": 0,
                "row": 1,
                "col": 1,
                "text": "11.5",
            },
            {"op": "set_speaker_notes", "slide_index": 2, "notes": "Confirm Q4 review date with IC chair"},
            {
                "op": "add_slide",
                "heading": "Appendix: Stress Sensitivity",
                "bullets": ["+200bp scenario holds 3.8x"],
                "insert_at": 4,
            },
        ],
        provenance=prov,
        title="Northwind IC Deck v2",
    )
    assert m_mut["slide_count"] == 6

    reparsed = extend_slides.parse_bundle(mutated, {"includeNotes": True})
    assert len(reparsed["slides"]) == 6
    all_text = "\n".join(b.get("content", "") for b in reparsed["blocks"])
    assert "$16.5M" in all_text
    assert "11.5" in all_text
    assert "Appendix: Stress Sensitivity" in all_text
    assert "Confirm Q4 review date with IC chair" in all_text

    mutated2, m_mut2 = mutate_pptx(
        mutated,
        [
            {"op": "delete_slide", "slide_index": 4},
            {"op": "reorder_slides", "order": [0, 2, 1, 3, 4]},
        ],
        provenance=prov,
    )
    assert m_mut2["slide_count"] == 5
    inspected2 = inspect_office(mutated2, filename="deck.pptx")
    assert next(b["content"] for b in inspected2["slides"][1]["blocks"] if b["content"]) == "Recommendation"
