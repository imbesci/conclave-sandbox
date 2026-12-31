from __future__ import annotations

import base64
import io
import zipfile

import pytest
from lxml import etree as LET
from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx
from sandbox_mcp.office.pptx.inspecting import inspect_pptx
from sandbox_mcp.office_worker.bundle import _runtime_bundle_b64
from sandbox_mcp.office_worker.in_process import run_office_worker
from sandbox_mcp.pptx_templates.images import (
    _parse_jpeg_dims_pure,
    _parse_png_dims_pure,
    validate_and_measure_image,
)

from tests.office.corporate_decks.helpers import (
    _NS_P,
    _build_corporate_template,
    _make_jpeg,
    _make_png,
    _prov,
)

_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


@pytest.mark.parametrize(("is_potx", "zero_slides"), [(False, False), (True, False), (True, True)])
def test_corporate_powerpoint_template_inheritance_potx_and_mip(is_potx: bool, zero_slides: bool):
    prov = _prov()
    tpl = _build_corporate_template(
        is_potx=is_potx,
        zero_slides=zero_slides,
        slide_w=9_144_000,
        slide_h=6_858_000,
        include_mip=True,
        include_macros=True,
    )

    insp = inspect_pptx(tpl)
    tinfo = insp["template_info"]
    assert tinfo["is_template"] is is_potx
    assert tinfo["styling_mode"] == "theme_master"
    assert tinfo["slide_size"]["aspect"] == "4:3"
    assert tinfo["theme"]["name"] == "AcmeCorp"
    assert tinfo["theme"]["colors"]["accent1"] == "C8102E"
    assert tinfo["theme"]["colors"]["dk1"] == "102030"
    assert tinfo["theme"]["major_font"] == "Georgia"
    assert tinfo["theme"]["minor_font"] == "Arial"
    assert tinfo["layout_count"] == 6
    roles = {l["name"]: l["role"] for l in tinfo["layouts"]}
    assert roles["Title Slide"] == "cover"
    assert roles["Section Header"] == "section"
    assert roles["Title and Content"] == "content"
    assert roles["Two Content"] == "two_column"
    assert roles["Title Only"] == "title_only"
    tc_lay_compact = next(l for l in tinfo["layouts"] if l["name"] == "Title and Content")
    assert tc_lay_compact["role"] == "content" and "placeholders" not in tc_lay_compact
    insp_detail = inspect_pptx(tpl, template_only=True)
    tc_lay = next(l for l in insp_detail["template_info"]["layouts"] if l["name"] == "Title and Content")
    assert all("bounds" in ph for ph in tc_lay["placeholders"])

    sections = [
        {"heading": "Market Context", "layout": "section", "subtitle": "Macro Backdrop"},
        {"heading": "Key Highlights", "bullets": ["**Revenue:** Up 18%.", "**Margin:** Expanded 210 bps."]},
        {
            "heading": "Side-by-Side Comparison",
            "columns": [
                {"heading": "Bull Case", "bullets": ["Faster enterprise adoption"]},
                {"heading": "Bear Case", "bullets": ["FX headwinds"]},
            ],
        },
        {
            "heading": "KPI Dashboard",
            "metrics": [
                {"label": "ARR", "value": "$120M", "delta": "+22%", "icon": "dollar"},
                {"label": "Enterprise Clients", "value": "1,420", "icon": "users"},
            ],
            "table": {
                "columns": ["Region", "FY26 ($M)"],
                "rows": [["NA", "72.0"], ["EMEA", "48.0"]],
                "total_row": True,
            },
        },
    ]

    out1, meta1 = create_pptx(
        title="Acme Q4 Board Deck",
        subtitle="Confidential Briefing",
        sections=sections,
        provenance=prov,
        template_bytes=tpl,
        include_provenance_slide=True,
    )
    out2, _ = create_pptx(
        title="Acme Q4 Board Deck",
        subtitle="Confidential Briefing",
        sections=sections,
        provenance=prov,
        template_bytes=tpl,
        include_provenance_slide=True,
    )
    assert out1 == out2, "Template-backed corporate deck must be byte-deterministic"
    assert meta1["template_used"] is True
    assert meta1["slide_count"] == 6
    assert meta1["layouts_used"][:5] == [
        "Title Slide",
        "Section Header",
        "Title and Content",
        "Two Content",
        "Title Only",
    ]
    verify_office_output_invariants(out1, original_bytes=tpl, fmt="pptx", expected_provenance=prov)

    with zipfile.ZipFile(io.BytesIO(out1)) as zf:
        names = set(zf.namelist())
        assert "ppt/vbaProject.bin" not in names
        assert "ppt/embeddings/evil.bin" not in names
        assert "ppt/media/corp_master_logo.png" in names, (
            "Master corporate logo must survive sample-slide cleanup!"
        )
        assert "ppt/media/sample_only.jpg" not in names, (
            "Unreferenced sample-slide-only photo must be pruned!"
        )
        assert "docMetadata/LabelInfo.xml" in names
        ct = zf.read("[Content_Types].xml").decode()
        assert "presentationml.presentation.main+xml" in ct
        assert "presentationml.template.main+xml" not in ct
        pres = LET.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres.find(f"{{{_NS_P}}}sldSz")
        assert sld_sz is not None and sld_sz.get("cx") == "9144000" and sld_sz.get("cy") == "6858000"
        rels_root = LET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rid_map = {r.get("Id"): r.get("Target") for r in rels_root.findall(f"{{{_NS_REL}}}Relationship")}
        ordered_parts = [
            "ppt/"
            + rid_map[
                el.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            ].lstrip("/")
            for el in pres.findall(f".//{{{_NS_P}}}sldIdLst/{{{_NS_P}}}sldId")
        ]
        s1_xml = zf.read(ordered_parts[0]).decode()
        assert '<p:ph type="ctrTitle"/>' in s1_xml
        assert "<p:bg>" not in s1_xml
        s3_xml = zf.read(ordered_parts[2]).decode()
        assert '<p:ph type="title"/>' in s3_xml
        assert '<p:ph idx="1"/>' in s3_xml
        s5_xml = zf.read(ordered_parts[4]).decode()
        assert '<a:schemeClr val="accent1"/>' in s5_xml


def test_template_clone_slide_and_mutate_duplicate_image_icon_theme():
    prov = _prov()
    tpl = _build_corporate_template(is_potx=False, zero_slides=False)
    new_hero = _make_png(200, 120, (0, 133, 124))

    deck, meta = create_pptx(
        title="Cloned Deal Deck",
        sections=[
            {
                "clone_slide": 0,
                "replacements": {"{{DECK_TITLE}}": "Project Helios"},
                "notes": "Custom cloned cover notes",
            },
            {"heading": "Deal Terms", "bullets": ["Purchase price $250M"]},
        ],
        provenance=prov,
        template_bytes=tpl,
        slide_images={0: new_hero},
    )
    assert meta["slide_count"] == 2
    insp = inspect_pptx(deck, include_notes=True)
    all_txt = "\n".join(b["content"] for s in insp["slides"] for b in s["blocks"])
    assert "Project Helios" in all_txt
    assert "{{DECK_TITLE}}" not in all_txt
    assert "Custom cloned cover notes" in all_txt

    alt_img = _make_jpeg(180, 120, (50, 90, 160))
    mut, m_meta = mutate_pptx(
        deck,
        [
            {
                "op": "duplicate_slide",
                "slide_index": 0,
                "insert_at": 1,
                "copy_notes": True,
                "replacements": {"Project Helios": "Project Helios — Appendix"},
            },
            {
                "op": "add_slide",
                "heading": "Two Column Summary",
                "layout": "Two Content",
                "columns": [
                    {"heading": "Strengths", "bullets": ["Recurring revenue"]},
                    {"heading": "Mitigants", "bullets": ["Fixed-rate hedge"]},
                ],
            },
            {"op": "replace_image", "slide_index": 1, "shape_name": "HeroPhoto", "image_bytes": alt_img},
            {
                "op": "add_image",
                "slide_index": 2,
                "x_in": 8.0,
                "y_in": 4.2,
                "width_in": 3.5,
                "height_in": 2.0,
                "image_bytes": new_hero,
            },
            {
                "op": "add_icon",
                "slide_index": 2,
                "icon": "shield_check",
                "x_in": 0.7,
                "y_in": 4.8,
                "size_in": 0.6,
            },
            {
                "op": "update_theme",
                "colors": {"accent1": "#0066CC"},
                "heading_font": "Trebuchet MS",
                "body_font": "Verdana",
            },
        ],
        provenance=prov,
        title="Project Helios v2",
    )
    assert m_meta["slide_count"] == 4
    verify_office_output_invariants(mut, original_bytes=deck, fmt="pptx", expected_provenance=prov)

    with zipfile.ZipFile(io.BytesIO(mut)) as zf:
        notes_targets = []
        for rp in [k for k in zf.namelist() if k.startswith("ppt/slides/_rels/")]:
            root = LET.fromstring(zf.read(rp))
            for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
                if (rel.get("Type") or "").endswith("/notesSlide"):
                    notes_targets.append((rp, rel.get("Target")))
        unique_notes = {tgt for _, tgt in notes_targets}
        assert len(unique_notes) == len(notes_targets) and len(unique_notes) >= 2

        txml = zf.read("ppt/theme/theme1.xml").decode()
        assert "0066CC" in txml
        assert 'typeface="Trebuchet MS"' in txml
        assert 'typeface="Verdana"' in txml

    insp_mut = inspect_pptx(mut)
    mut_txt = "\n".join(b["content"] for s in insp_mut["slides"] for b in s["blocks"])
    assert "Project Helios — Appendix" in mut_txt
    assert "Recurring revenue" in mut_txt


def test_image_validation_guards_and_pure_python_fallback():
    png = _make_png(64, 32)
    jpg = _make_jpeg(80, 50)
    assert validate_and_measure_image(png) == (64, 32, "png")
    assert validate_and_measure_image(jpg) == (80, 50, "jpeg")
    assert _parse_png_dims_pure(png) == (64, 32)
    assert _parse_jpeg_dims_pure(jpg) == (80, 50)

    with pytest.raises(ValueError, match="unsupported image format"):
        validate_and_measure_image(b"<svg><script>alert(1)</script></svg>")
    with pytest.raises(ValueError, match="non-empty"):
        validate_and_measure_image(b"")
    with pytest.raises(ValueError, match="invalid"):
        validate_and_measure_image(b"\x89PNG\r\n\x1a\ncorrupt")


@pytest.mark.asyncio
async def test_office_worker_bundle_and_subprocess_with_template_and_logo():
    bundle_bytes = base64.b64decode(_runtime_bundle_b64())
    with zipfile.ZipFile(io.BytesIO(bundle_bytes)) as zf:
        names = set(zf.namelist())
        assert {
            "pptx_icons.py",
            "pptx_templates.py",
            "pptx_builder.py",
            "office.py",
            "office_worker.py",
        }.issubset(names)

    tpl = _build_corporate_template(is_potx=True, zero_slides=True)
    logo = _make_png(100, 36)
    res = await run_office_worker(
        "create",
        params={
            "format": "pptx",
            "title": "Worker Branded Deck",
            "sections": [
                {
                    "heading": "Executive Priorities",
                    "layout": "icon_grid",
                    "icon_items": [
                        {"icon": "target", "heading": "Focus", "text": "Core markets"},
                        {"icon": "shield", "heading": "Trust", "text": "Zero breaches"},
                    ],
                }
            ],
            "template_b64": base64.b64encode(tpl).decode("ascii"),
            "logo_b64": base64.b64encode(logo).decode("ascii"),
            "brand": {"footer_text": "ACME INTERNAL"},
        },
        provenance=_prov(),
    )
    assert res["ok"] is True
    assert res["meta"]["template_used"] is True
    assert res["meta"]["slide_count"] == 2
    verify_office_output_invariants(res["data"], original_bytes=tpl, fmt="pptx", expected_provenance=_prov())
