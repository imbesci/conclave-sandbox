from __future__ import annotations

import json

import pytest

from tests.tools.helpers import artifact, epoch_of, payload, text, tool


def test_excel_sort_rows_and_clear_fill_preserve_formulas_and_styles():
    """mutate_xlsx supports sort_rows (shifting same-row formulas & preserving styles + cross-sheet refs) and clear_fill."""
    import duke_sheets
    from sandbox_mcp.office.formulas.references import _shift_formula_row_refs
    from sandbox_mcp.office.xlsx.cells import _duke_save_bytes
    from sandbox_mcp.office.xlsx.editing import mutate_xlsx

    assert _shift_formula_row_refs("=H5*J5/100+$H$15+SUM(B5:D5)+'Sector Summary'!B5:C5", 5, 8) == (
        "=H8*J8/100+$H$15+SUM(B8:D8)+'Sector Summary'!B5:C5"
    )
    assert _shift_formula_row_refs('=IF(A5="B5",Sheet2!B5:C5,E5)', 5, 2) == '=IF(A2="B5",Sheet2!B5:C5,E2)'

    wb0 = duke_sheets.Workbook()
    ws0 = wb0.get_sheet(0)
    ws0.set_cell("A4", "Issuer")
    ws0.set_cell("B4", "Ticker")
    ws0.set_cell("C4", "Notional")
    ws0.set_cell("D4", "Price")
    ws0.set_cell("E4", "Market Value")
    rows = [
        ("Northwind Logistics", "NWL", 100.0, 96.5),
        ("Harbor Utilities", "HBU", 95.0, 101.2),
        ("Apex BioLabs", "APXB", 48.0, 98.4),
    ]
    for idx, (issuer, ticker, notional, price) in enumerate(rows, start=5):
        ws0.set_cell(f"A{idx}", issuer)
        ws0.set_cell(f"B{idx}", ticker)
        ws0.set_cell(f"C{idx}", notional)
        ws0.set_cell(f"D{idx}", price)
        ws0.set_formula(f"E{idx}", f"=C{idx}*D{idx}/100")
    ws0.set_cell("A8", "Total")
    ws0.set_formula("C8", "=SUM(C5:C7)")
    ws0.set_formula("E8", "=SUM(E5:E7)")
    raw = _duke_save_bytes(wb0)

    styled, _ = mutate_xlsx(
        raw,
        [
            {
                "op": "set_range_style",
                "range": "A4:E8",
                "style": {"fill": {"color": "#E8EEF9"}, "font": {"bold": True}},
            },
            {"op": "sort_rows", "start_row": 5, "end_row": 7, "sort_by_column": "B", "order": "asc"},
            {"op": "clear_fill", "range": "A4:E8"},
        ],
        update_provenance_sheet=False,
    )
    wb = duke_sheets.Workbook.from_bytes(styled)
    wb.calculate()
    ws = wb.get_sheet(0)
    assert [ws.get_cell(f"B{r}").to_python() for r in (5, 6, 7)] == ["APXB", "HBU", "NWL"]
    assert ws.get_formula_at(4, 4) == "=C5*D5/100"
    assert ws.get_formula_at(5, 4) == "=C6*D6/100"
    assert ws.get_formula_at(6, 4) == "=C7*D7/100"
    assert round(ws.get_calculated_value_at(4, 4).to_python(), 3) == round(48.0 * 98.4 / 100.0, 3)
    assert round(ws.get_calculated_value_at(6, 4).to_python(), 3) == round(100.0 * 96.5 / 100.0, 3)
    assert round(ws.get_calculated_value_at(7, 4).to_python(), 3) == round(
        (48.0 * 98.4 + 95.0 * 101.2 + 100.0 * 96.5) / 100.0, 3
    )
    st5 = ws.get_cell_style("A5")
    assert st5.fill.fill_type == "none"
    assert st5.font.bold is True

    with pytest.raises(ValueError, match="Supported ops:.*sort_rows.*clear_fill"):
        mutate_xlsx(raw, [{"op": "bogus_op"}])


def test_modern_16x9_pptx_kpis_charts_tables_determinism_and_schema_validation():
    """Executive 16:9 PPTX generator produces widescreen slides with KPI cards, high-DPI deterministic PNG charts,
    proportional tables, forgiving key aliases, optional provenance appendix, and clear errors on empty slides."""
    import io
    import zipfile

    from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
    from sandbox_mcp.office.pptx.creating import create_pptx
    from sandbox_mcp.office.provenance import DeliverableProvenance

    prov = DeliverableProvenance(
        space_id="sp_demo",
        epoch=2,
        task_id="t_demo1",
        root_task_id="t_demo1",
        sources=["Credit_Equities_Desk_Portfolio_Tracker_Dec2026.xlsx"],
        generated_at="2026-12-23T22:00:00Z",
    )
    sections = [
        {
            "kicker": "PORTFOLIO SNAPSHOT",
            "title": "Executive Summary",
            "subtitle": "Combined $670M gross exposure with 72.8% Investment Grade credit quality.",
            "metrics": [
                {"label": "Gross Exposure", "value": "$670M", "delta": "+4.2% QoQ", "tone": "positive"},
                {"label": "Limit Utilization", "value": "56.1%", "delta": "$525M headroom"},
                {"label": "IG Allocation", "value": "72.8%", "delta": "+180 bps vs Q3", "tone": "positive"},
                {
                    "label": "Unrealized P&L",
                    "value": "+$18.4M",
                    "delta": "Across 14 positions",
                    "tone": "positive",
                },
            ],
            "columns": [
                {
                    "heading": "Credit Desk Highlights",
                    "bullets": [
                        "**Utilities Overweight:** Harbor Utilities 2030 notes lead carry at +145 bps OAS.",
                        "**Tight Risk Discipline:** Northwind Logistics capped below 4.75x covenant ceiling.",
                    ],
                },
                {
                    "heading": "Q1 2027 Priorities",
                    "bullets": [
                        "**Refinancing Wall:** Monitor 2028 maturities in Kestrel Pharma.",
                        "**Dry Powder:** Retain $150M liquidity for Q1 primary new-issue calendar.",
                    ],
                },
            ],
            "callout": {
                "title": "Committee Action",
                "text": "Maintain current credit limits and approve +$25M Utilities IG allocation.",
                "tone": "positive",
            },
        },
        {
            "kicker": "SECTOR ALLOCATION",
            "heading": "Exposure by Sector & Desk",
            "subtitle": "Utilities and Transport account for 61% of deployed capital.",
            "chart": {
                "type": "grouped_bar",
                "title": "Deployed Capital ($M)",
                "labels": ["Utilities", "Transport", "Healthcare", "Industrials", "Tech"],
                "series": [
                    {"name": "Credit", "values": [180, 145, 95, 65, 45]},
                    {"name": "Equities", "values": [55, 30, 25, 15, 15]},
                ],
                "value_prefix": "$",
                "value_suffix": "M",
            },
            "bullets": [
                "**Utilities ($235M):** Core defensive anchor with regulated rate-base growth.",
                "**Transport ($175M):** Northwind TLB hedged via 5Y CDS protection.",
                "**Healthcare ($120M):** Kestrel Pharma sized for 2028 patent cliff.",
            ],
        },
        {
            "kicker": "RATING MIX",
            "heading": "Credit Quality Distribution",
            "chart": {
                "type": "donut",
                "labels": ["A- / A", "BBB", "BB", "B+"],
                "series": [{"name": "Exposure", "values": [240, 248, 132, 50]}],
                "value_prefix": "$",
                "value_suffix": "M",
            },
            "text": "Portfolio maintains a solid **72.8% Investment Grade** core with selective BB crossover exposure.",
        },
        {
            "kicker": "HOLDINGS SCHEDULE",
            "heading": "Top Credit & Equity Positions",
            "table": {
                "columns": ["Issuer", "Sector", "Rating", "Notional ($M)", "Price", "P&L ($M)"],
                "rows": [
                    ["Harbor Utilities", "Utilities", "A-", "$180.0", "101.2", "+$5.4"],
                    ["Northwind Logistics", "Transport", "BB", "$145.0", "96.5", "+$4.1"],
                    ["Kestrel Pharma", "Healthcare", "BBB", "$95.0", "99.8", "+$2.8"],
                    ["Total Top 3", "", "", "$420.0", "99.3", "+$12.3"],
                ],
                "footnote": "Source: Credit & Equities Desk Portfolio Tracker, December 2026.",
            },
        },
    ]

    b1, meta1 = create_pptx(
        title="Credit & Equities Desk Review",
        subtitle="December 2026 Portfolio Snapshot & Q1 2027 Outlook",
        sections=sections,
        provenance=prov,
        theme="institutional",
    )
    b2, _ = create_pptx(
        title="Credit & Equities Desk Review",
        subtitle="December 2026 Portfolio Snapshot & Q1 2027 Outlook",
        sections=sections,
        provenance=prov,
        theme="institutional",
    )
    assert b1 == b2
    assert meta1["slide_count"] == 5
    verify_office_output_invariants(b1, fmt="pptx", expected_provenance=prov)

    with zipfile.ZipFile(io.BytesIO(b1)) as zf:
        names = set(zf.namelist())
        pres = zf.read("ppt/presentation.xml").decode("utf-8")
        assert 'cx="12192000" cy="6858000" type="screen16x9"' in pres
        assert "ppt/media/chart1.png" in names
        assert "ppt/media/chart2.png" in names
        assert 'Extension="png"' in zf.read("[Content_Types].xml").decode("utf-8")
        assert "CONCLAVE VERIFIED" in zf.read("ppt/notesSlides/notesSlide1.xml").decode("utf-8")
        s2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "Executive Summary" in s2_xml
        assert "CONCLAVE VERIFIED" in s2_xml
        assert "tsk_demo" not in s2_xml
        assert "No items." not in s2_xml

    b_hdr, _ = create_pptx(
        title="Header Alias Check",
        sections=[
            {
                "heading": "Holdings",
                "table": {"headers": ["Issuer", "Notional"], "rows": [["Northwind", "$68M"]]},
            }
        ],
        provenance=prov,
    )
    with zipfile.ZipFile(io.BytesIO(b_hdr)) as zf:
        s2_hdr = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "Issuer" in s2_hdr and "Notional" in s2_hdr and "Col 1" not in s2_hdr

    b_dark, meta_dark = create_pptx(
        title="Midnight Executive Deck",
        sections=[
            {"layout": "section", "heading": "Part I: Macro"},
            {"heading": "Rates", "content": ["Fed on hold"]},
        ],
        provenance=prov,
        theme="midnight",
        include_provenance_slide=True,
    )
    assert meta_dark["slide_count"] == 4
    verify_office_output_invariants(b_dark, fmt="pptx", expected_provenance=prov)

    with pytest.raises(ValueError, match="slide section 1.*has no content"):
        create_pptx(title="Broken", sections=[{"unknown_field": 123}], provenance=prov)


async def test_deliverables_embed_real_cited_sources_deterministically_and_no_preapproval_taint(
    core, stack, world, task
):
    """Quick wins verification:
    1. office_create & render_deliverable embed real cited primary sources (NOT 'workspace-derived') while
       preserving exact byte-determinism across sibling reads & approval retries via sandbox_source_snapshot.
    2. office_mutate does NOT taint sandbox_workspace in Postgres before approval passes!
    """
    import io
    import os
    import zipfile

    import psycopg
    from conclave_mcp_kit import ArtifactStore

    s = stack["session"].url
    t = task(space="personal_ana", who="ana")
    core.post(
        f"{s}/v1/tasks/{t}/reads",
        json={
            "server": "store1",
            "items": [
                {
                    "label_id": world["credit"],
                    "object_ref": "exp-northwind-q4",
                    "evidence": {"kind": "record", "title": "Northwind Q4 Exposure"},
                }
            ],
        },
    ).raise_for_status()

    xl = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "xlsx",
            "path": "out/cited_model.xlsx",
            "title": "Northwind Cited Model",
            "sheets": [{"name": "Summary", "columns": ["Metric", "Value"], "rows": [["Exposure", 15]]}],
        },
    )
    assert not xl.is_error, text(xl)
    xl_out = payload(xl)
    assert any("exp-northwind-q4" in str(src) for src in xl_out["sources"])
    xl_art = core.get(f"{s}/v1/artifacts/{xl_out['artifact_id']}").json()
    xl_bytes = await ArtifactStore().get(xl_art["uri"])
    with zipfile.ZipFile(io.BytesIO(xl_bytes)) as zf:
        custom_xml = zf.read("docProps/custom.xml").decode("utf-8")
        assert "exp-northwind-q4" in custom_xml
        assert "workspace-derived" not in custom_xml

    pdf = await tool(
        core,
        stack,
        t,
        "render_deliverable",
        {
            "format": "pdf",
            "filename": "cited_brief.pdf",
            "title": "Northwind Cited Brief",
            "sections": [{"heading": "Summary", "bullets": ["Net exposure stands at $15.0M."]}],
        },
    )
    assert not pdf.is_error, text(pdf)
    pdf_out = payload(pdf)
    assert any("exp-northwind-q4" in str(src) for src in pdf_out["sources"])

    ep = epoch_of(core, stack, "personal_ana")
    falcon_xl = await artifact(
        core, stack, "personal_ana", ep, [world["falcon"]], "falcon_base.xlsx", xl_bytes
    )
    core.post(
        f"{s}/v1/principals",
        json={
            "principal_id": "sbx_comp",
            "display_name": "SBX Compliance",
            "barrier": "public",
            "is_compliance": True,
            "groups": ["credit"],
        },
    ).raise_for_status()
    core.post(
        f"{s}/v1/roles", json={"principal_id": "sbx_comp", "role": "compliance_admin", "scope_id": "*"}
    ).raise_for_status()
    pol = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sbx_comp",
            "name": "SBX Mutate Gate",
            "owner_tier": "compliance",
            "space_id": "personal_ana",
            "tool_pattern": "sandbox.export",
            "stages": [{"role": "compliance"}],
            "enabled": True,
        },
    ).json()
    try:
        t_mut = task(space="personal_ana", who="ana")
        await tool(core, stack, t_mut, "write_file", {"path": "notes.txt", "content": "clean"})
        pending = await tool(
            core,
            stack,
            t_mut,
            "office_mutate",
            {
                "artifact_id": falcon_xl,
                "output_path": "out/falcon_v2.xlsx",
                "operations": [{"op": "set_cell", "sheet": "Summary", "cell": "B2", "value": 20}],
            },
        )
        assert not pending.is_error, text(pending)
        p_out = json.loads(pending.content[0].text)
        assert p_out["status"] == "approval_required"
        aid = p_out["approval_id"]
        apr_row = core.get(f"{s}/v1/approvals/{aid}", params={"viewer": "sbx_comp"}).json()
        approved_sha = apr_row["summary"]["args"]["content_sha256"]

        with psycopg.connect(os.environ["SANDBOX_DB_URL"]) as conn:
            row = conn.execute(
                "select s.label_ids, b.label_ids from sandbox_session s join sandbox b using (sandbox_id) "
                "where s.space_id = 'personal_ana' and s.state not in ('closing', 'closed', 'failed')"
            ).fetchone()
            assert row is not None
            assert world["falcon"] in (row[0] or []), (
                "session must be tainted before falcon bytes enter sandbox!"
            )
            assert world["falcon"] in (row[1] or []), (
                "sandbox must be tainted before falcon bytes enter sandbox!"
            )
        listed_pre = payload(await tool(core, stack, t_mut, "list_files", {}))
        assert all(f["path"] != "out/falcon_v2.xlsx" for f in listed_pre["files"]), (
            "pre-approval office_mutate must not write output into /work!"
        )

        core.post(
            f"{s}/v1/tasks/{t_mut}/reads",
            json={
                "server": "store1",
                "items": [{"label_id": world["credit"], "object_ref": "late-sibling-ref"}],
            },
        ).raise_for_status()
        core.post(
            f"{s}/v1/approvals/{aid}/decide", json={"principal_id": "sbx_comp", "allow": True}
        ).raise_for_status()
        done = await tool(
            core,
            stack,
            t_mut,
            "office_mutate",
            {
                "artifact_id": falcon_xl,
                "output_path": "out/falcon_v2.xlsx",
                "operations": [{"op": "set_cell", "sheet": "Summary", "cell": "B2", "value": 20}],
            },
        )
        assert not done.is_error, text(done)
        d_out = payload(done)
        assert d_out["content_sha256"] == approved_sha
        assert d_out.get("artifact_id")
        with psycopg.connect(os.environ["SANDBOX_DB_URL"]) as conn:
            row2 = conn.execute(
                "select s.label_ids, b.label_ids from sandbox_session s join sandbox b using (sandbox_id) "
                "where s.space_id = 'personal_ana' and s.state not in ('closing', 'closed', 'failed')"
            ).fetchone()
            assert (
                row2 is not None and world["falcon"] in (row2[0] or []) and world["falcon"] in (row2[1] or [])
            )
    finally:
        core.delete(f"{s}/v1/approval-policies/{pol['policy_id']}", params={"actor": "sbx_comp"})
