from __future__ import annotations

from tests.tools.helpers import CSV, artifact, epoch_of, labels, payload, text, tool


async def test_extend_hq_office_mcp_tools_lifecycle_and_ifc(core, stack, world, task):
    """End-to-end sandbox MCP test for Extend-HQ Word/Excel/PowerPoint creation, inspection, mutation,
    export_html, IFC taint propagation, credential blocking, and content-bound approval gating."""
    s = stack["session"].url
    t = task()
    art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "positions.csv", CSV.encode()
    )
    await tool(core, stack, t, "load_data", {"artifact_id": art})

    doc_create = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "docx",
            "path": "memos/northwind.docx",
            "title": "Northwind Credit Memo",
            "sections": [{"heading": "Summary", "text": "Net exposure stands at $15M."}],
            "tables": [{"name": "Facilities", "columns": ["Facility", "Amount"], "rows": [["TLA", "10M"]]}],
        },
    )
    assert not doc_create.is_error, text(doc_create)
    doc_meta = payload(doc_create)
    assert doc_meta["processor"] == "extend-hq/extend-pages"
    assert world["credit"] in labels(doc_create)
    doc_art_id = doc_meta["artifact_id"]

    doc_insp = await tool(core, stack, t, "office_inspect", {"artifact_id": doc_art_id})
    assert not doc_insp.is_error, text(doc_insp)
    blocks = payload(doc_insp)["blocks"]
    target_blk = next(b for b in blocks if "$15M" in b["content"])

    doc_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "artifact_id": doc_art_id,
            "output_path": "memos/northwind_v2.docx",
            "operations": [
                {"op": "replace_text", "block_id": target_blk["id"], "find": "$15M", "replace": "$18M"},
                {
                    "op": "add_comment",
                    "block_id": target_blk["id"],
                    "text": "Approved by analyst",
                    "author": "Ana",
                },
            ],
        },
    )
    assert not doc_mut.is_error, text(doc_mut)
    assert world["credit"] in labels(doc_mut)
    doc_html = await tool(core, stack, t, "office_export_html", {"path": "memos/northwind_v2.docx"})
    assert not doc_html.is_error and "$18M" in payload(doc_html)["content"]

    xl_create = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "xlsx",
            "path": "models/nw.xlsx",
            "title": "NW Model",
            "tables": [
                {
                    "name": "Book",
                    "columns": ["Line", "Amount"],
                    "rows": [["TLA", 10.0], ["RCF", 5.0]],
                    "total_row": True,
                }
            ],
        },
    )
    assert not xl_create.is_error, text(xl_create)
    assert payload(xl_create)["processor"] == "extend-hq/duke-sheets"

    xl_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "models/nw.xlsx",
            "operations": [{"op": "set_cell", "sheet": "Financial Model", "cell": "B7", "value": 20.0}],
        },
    )
    assert not xl_mut.is_error, text(xl_mut)
    saved = [core.get(f"{s}/v1/artifacts/{payload(r)['artifact_id']}").json() for r in (xl_create, xl_mut)]
    assert [a["version"] for a in saved] == [1, 2] and saved[0]["series_id"] == saved[1]["series_id"], (
        "saving the same file name again in a run must add a version, not a second file"
    )
    xl_insp = await tool(
        core, stack, t, "office_inspect", {"path": "models/nw.xlsx", "sheet_name": "Financial Model"}
    )
    assert not xl_insp.is_error
    total_row = next(r for r in payload(xl_insp)["sheets"][0]["rows"] if r["row"] == 9)
    total_cell = next(c for c in total_row["cells"] if c["cell"] == "B9")
    assert total_cell["calculated"] == 25.0

    ppt_create = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/ic.pptx",
            "title": "Northwind IC Deck",
            "sections": [{"heading": "Overview", "bullets": ["Exposure $15M"]}],
        },
    )
    assert not ppt_create.is_error, text(ppt_create)
    assert payload(ppt_create)["processor"] == "extend-hq/extend-slides"
    ppt_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "decks/ic.pptx",
            "operations": [
                {"op": "replace_text", "find": "$15M", "replace": "$25M"},
                {"op": "add_slide", "heading": "Risks", "bullets": ["Refinancing wall 2028"]},
            ],
        },
    )
    assert not ppt_mut.is_error and payload(ppt_mut)["slide_count"] == 3
    ppt_html = await tool(core, stack, t, "office_export_html", {"path": "decks/ic.pptx"})
    assert (
        not ppt_html.is_error
        and "$25M" in payload(ppt_html)["content"]
        and "Refinancing wall 2028" in payload(ppt_html)["content"]
    )

    rd_docx = await tool(
        core,
        stack,
        t,
        "render_deliverable",
        {
            "format": "docx",
            "title": "Board Memo",
            "sections": [{"heading": "Thesis", "bullets": ["Solid cash flow"]}],
        },
    )
    assert not rd_docx.is_error and payload(rd_docx)["format"] == "docx"

    cred_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "memos/northwind.docx",
            "operations": [{"op": "append_paragraph", "text": "Leak AKIAIOSFODNN7EXAMPLE"}],
        },
    )
    assert cred_mut.is_error and "credential" in text(cred_mut).lower()

    falcon_art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["falcon"]], "secret.docx", b"PK\x03\x04"
    )
    forb = await tool(core, stack, t, "office_inspect", {"artifact_id": falcon_art})
    assert forb.is_error and "isn't available" in text(forb)

    pol = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sb_comp",
            "name": "Office mutation gate",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.office_mutate",
            "stages": [{"role": "requester"}],
            "enabled": True,
        },
    ).json()
    try:
        gated = await tool(
            core,
            stack,
            t,
            "office_mutate",
            {
                "path": "memos/northwind.docx",
                "output_path": "memos/gated.docx",
                "operations": [{"op": "append_paragraph", "text": "Committee sign-off pending."}],
            },
        )
        assert not gated.is_error and gated.meta["conclave"]["status"] == "approval_required"
        apr_id = gated.meta["conclave"]["approval_id"]
        assert (
            core.post(
                f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "ana", "allow": True}
            ).json()["status"]
            == "approved"
        )
        ok_mut = await tool(
            core,
            stack,
            t,
            "office_mutate",
            {
                "path": "memos/northwind.docx",
                "output_path": "memos/gated.docx",
                "operations": [{"op": "append_paragraph", "text": "Committee sign-off pending."}],
            },
        )
        assert not ok_mut.is_error and payload(ok_mut)["artifact_id"].startswith("art_")
    finally:
        core.patch(
            f"{s}/v1/approval-policies/{pol['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()
