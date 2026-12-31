from __future__ import annotations

from tests.tools.helpers import artifact, epoch_of, labels, payload, text, tool


async def test_corporate_pptx_template_branding_icons_and_ifc_propagation(core, stack, world, task):
    """End-to-end MCP lifecycle for corporate .potx/.pptx templates, Brand Kits, logos, icons, slide cloning,
    DLP enforcement on brand fields, and strict IFC label propagation across template/logo/image artifacts."""
    import io
    import zipfile

    from PIL import Image
    from sandbox_mcp.office.pptx.creating import create_pptx
    from sandbox_mcp.office.provenance import DeliverableProvenance

    t = task()
    ep = epoch_of(core, stack, "room")

    base_deck, _ = create_pptx(
        title="Corporate Template",
        sections=[{"heading": "Sample Slide", "bullets": ["{{CLIENT_NAME}} overview"]}],
        provenance=DeliverableProvenance(
            space_id="sp_t", epoch=1, task_id="t0", root_task_id="r0", sources=[]
        ),
        brand={
            "brand_name": "Acme Corp",
            "primary": "#003A70",
            "accent": "#C8102E",
            "heading_font": "Georgia",
            "body_font": "Arial",
        },
    )
    buf_potx = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_deck)) as zin, zipfile.ZipFile(buf_potx, "w") as zout:
        for info in zin.infolist():
            raw = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                raw = raw.replace(
                    b"presentationml.presentation.main+xml",
                    b"presentationml.template.main+xml",
                )
            zout.writestr(info, raw)
    tpl_bytes = buf_potx.getvalue()

    img_buf = io.BytesIO()
    Image.new("RGB", (120, 40), (0, 58, 112)).save(img_buf, format="PNG")
    logo_bytes = img_buf.getvalue()

    tpl_art = await artifact(core, stack, "room", ep, [world["credit"]], "acme_corp.potx", tpl_bytes)
    logo_art = await artifact(core, stack, "room", ep, [world["credit"]], "acme_logo.png", logo_bytes)
    falcon_tpl = await artifact(core, stack, "room", ep, [world["falcon"]], "secret_tpl.potx", tpl_bytes)

    insp = await tool(core, stack, t, "office_inspect", {"artifact_id": tpl_art})
    assert not insp.is_error, text(insp)
    tinfo = payload(insp)["template_info"]
    assert tinfo["is_template"] is True
    assert tinfo["theme"]["major_font"] == "Georgia"
    assert world["credit"] in labels(insp)

    forb_tpl = await tool(
        core,
        stack,
        t,
        "office_create",
        {"format": "pptx", "path": "decks/forb.pptx", "title": "Nope", "template_artifact_id": falcon_tpl},
    )
    assert forb_tpl.is_error and "isn't available" in text(forb_tpl)

    dlp_brand = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/dlp.pptx",
            "title": "DLP Test",
            "brand": {"footer_text": "Leak AKIAIOSFODNN7EXAMPLE"},
            "sections": [{"heading": "One", "bullets": ["Clean"]}],
        },
    )
    assert dlp_brand.is_error and "credential" in text(dlp_brand).lower()

    created = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/acme_board.pptx",
            "title": "Acme Q4 Board Deck",
            "template_artifact_id": tpl_art,
            "brand": {
                "footer_text": "CONFIDENTIAL — ACME CORP",
                "logo_artifact_id": logo_art,
            },
            "sections": [
                {"clone_slide": 1, "replacements": {"{{CLIENT_NAME}}": "Northwind"}},
                {
                    "heading": "Strategic Pillars",
                    "layout": "icon_grid",
                    "icon_items": [
                        {"icon": "revenue", "heading": "Growth", "text": "+22% YoY"},
                        {"icon": "compliance", "heading": "Trust", "text": "Zero incidents"},
                    ],
                },
                {
                    "heading": "Roadmap",
                    "layout": "process",
                    "steps": [
                        {"date": "Q1", "icon": "search", "heading": "Audit", "text": "Baseline"},
                        {"date": "Q2", "icon": "rocket", "heading": "Launch", "text": "Go live"},
                    ],
                },
            ],
        },
    )
    assert not created.is_error, text(created)
    c_meta = payload(created)
    assert c_meta["template_used"] is True
    assert c_meta["slide_count"] == 4
    assert world["credit"] in labels(created)

    mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "decks/acme_board.pptx",
            "operations": [
                {"op": "duplicate_slide", "slide_index": 1, "replacements": {"Northwind": "Harbor"}},
                {
                    "op": "add_icon",
                    "slide_index": 2,
                    "icon": "shield_check",
                    "x_in": 0.7,
                    "y_in": 0.5,
                    "size_in": 0.5,
                },
                {
                    "op": "add_image",
                    "slide_index": 2,
                    "image_artifact_id": logo_art,
                    "x_in": 9.5,
                    "y_in": 0.4,
                    "width_in": 1.5,
                    "height_in": 0.5,
                },
                {"op": "update_theme", "colors": {"accent1": "#0055AA"}, "heading_font": "Trebuchet MS"},
            ],
        },
    )
    assert not mut.is_error, text(mut)
    assert payload(mut)["slide_count"] == 5
    assert world["credit"] in labels(mut)
