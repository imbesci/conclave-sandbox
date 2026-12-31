from __future__ import annotations

import pytest
from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx
from sandbox_mcp.office.pptx.inspecting import inspect_pptx

from tests.office.corporate_decks.helpers import _build_corporate_template, _make_png, _prov, _rezip, _unzip


def test_layouts_fonts_and_placeholders_follow_the_template():
    """Verify multi-master dark layouts (M5), heavy 40-slide inspect budget + template_only (M6),
    persistent custom brand fonts + sfnt guard (M7), Comparison + Picture-with-Caption + logo placement (M8),
    clone edit warnings (M9), MPO JPEG, long layout truncation, slidenum field, and geometry clamping."""
    import json

    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme
    from sandbox_mcp.pptx_templates.fonts import validate_font_bytes
    from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template

    prov = _prov()

    parts = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    parts["ppt/slideMasters/slideMaster2.xml"] = (
        parts["ppt/slideMasters/slideMaster1.xml"]
        .replace(b'bg1="lt1" tx1="dk1"', b'bg1="dk1" tx1="lt1"')
        .replace(b'r:id="rId1"', b'r:id="rId1"')
    )
    parts["ppt/slideMasters/slideMaster2.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        b'<p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        b'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
        b'<p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" '
        b'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        b'<p:sldLayoutIdLst><p:sldLayoutId id="2147483700" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'
    )
    parts["ppt/slideMasters/_rels/slideMaster2.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout7.xml"/>'
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        b"</Relationships>"
    )
    parts["ppt/slideLayouts/slideLayout7.xml"] = parts["ppt/slideLayouts/slideLayout5.xml"].replace(
        b'name="Title Only"', b'name="Dark Title Only"'
    )
    parts["ppt/slideLayouts/_rels/slideLayout7.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster2.xml"/>'
        b"</Relationships>"
    )
    parts["ppt/presentation.xml"] = parts["ppt/presentation.xml"].replace(
        b"</p:sldMasterIdLst>", b'<p:sldMasterId id="2147483699" r:id="rId10"/></p:sldMasterIdLst>'
    )
    parts["ppt/_rels/presentation.xml.rels"] = parts["ppt/_rels/presentation.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster2.xml"/></Relationships>',
    )
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
        b'<Override PartName="/ppt/slideLayouts/slideLayout7.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>',
    )
    cat_mm = inspect_pptx_template(parts)
    dark_lay = next(l for l in cat_mm.layouts if l.name == "Dark Title Only")
    assert dark_lay.master_part == "ppt/slideMasters/slideMaster2.xml"
    assert dark_lay.bg_hex == "102030"
    mm_deck, _ = create_pptx(
        title="Multi Master",
        sections=[
            {
                "heading": "Dark Metric",
                "layout": "Dark Title Only",
                "metrics": [{"label": "ARR", "value": "$10M"}],
            }
        ],
        provenance=prov,
        template_bytes=_rezip(parts),
    )
    mm_parts = _unzip(mm_deck)
    dark_slide_xml = mm_parts["ppt/slides/slide3.xml"].decode()
    assert "FFFFFF" in dark_slide_xml

    heavy_sections = [
        {
            "heading": f"Slide {i + 1}",
            "bullets": [f"Detailed analytical point {j} " + ("x" * 120) for j in range(6)],
        }
        for i in range(40)
    ]
    heavy_deck, _ = create_pptx(
        title="Heavy 40", sections=heavy_sections, provenance=prov, template_bytes=_build_corporate_template()
    )
    insp_heavy = inspect_pptx(heavy_deck)
    assert len(json.dumps(insp_heavy)) <= 48_000
    assert "layouts" in insp_heavy["template_info"] and "theme" in insp_heavy["template_info"]
    insp_tpl_only = inspect_pptx(heavy_deck, template_only=True)
    assert insp_tpl_only["slides"] == []
    assert insp_tpl_only["template_info"]["layout_count"] == 6

    with pytest.raises(ValueError, match="TrueType"):
        validate_font_bytes(b"NOT_A_FONT_HEADER" * 10)
    assert validate_font_bytes(b"\x00\x01\x00\x00" + b"\x00" * 64) == ".ttf"
    assert validate_font_bytes(b"OTTO" + b"\x00" * 64) == ".otf"
    th = resolve_theme("institutional")
    chart = {
        "type": "bar",
        "title": "Rev",
        "labels": ["Q1", "Q2"],
        "series": [{"name": "s", "values": [10, 20]}],
    }
    p1 = _render_chart_png(chart, 5_000_000, 3_000_000, th)
    p2 = _render_chart_png(chart, 5_000_000, 3_000_000, th)
    assert p1 and p1 == p2

    p8 = _unzip(_build_corporate_template())
    p8["ppt/slideLayouts/slideLayout4.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="txAndTwoObj">'
        b'<p:cSld name="Comparison"><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="260000"/><a:ext cx="9792000" cy="700000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="3" name="LHdr"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="1200000"/><a:ext cx="5000000" cy="500000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="4" name="LBody"/><p:cNvSpPr/><p:nvPr><p:ph idx="2"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="1800000"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="5" name="RHdr"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="3"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="6000000" y="1200000"/><a:ext cx="5000000" cy="500000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="6" name="RBody"/><p:cNvSpPr/><p:nvPr><p:ph idx="4"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="6000000" y="1800000"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b"</p:spTree></p:cSld></p:sldLayout>"
    )
    p8["ppt/slideLayouts/slideLayout6.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="picTx">'
        b'<p:cSld name="Picture with Caption"><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Pic"/><p:cNvSpPr/><p:nvPr><p:ph type="pic" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="4" name="Cap"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b"</p:spTree></p:cSld></p:sldLayout>"
    )
    p8["ppt/slideLayouts/slideLayout1.xml"] = p8["ppt/slideLayouts/slideLayout1.xml"].replace(
        b'val="003A70"', b'val="F2F2F2"'
    )
    cat8 = inspect_pptx_template(p8)
    pic_lay = next(l for l in cat8.layouts if l.name == "Picture with Caption")
    assert pic_lay.role == "picture"
    assert len(pic_lay.body_placeholders()) == 1
    assert len(pic_lay.picture_placeholders()) == 1

    out8, meta8 = create_pptx(
        title="Comparison Deck",
        sections=[
            {
                "heading": "Buy vs Build",
                "columns": [
                    {"heading": "Buy", "bullets": ["Fast"]},
                    {"heading": "Build", "bullets": ["Custom"]},
                ],
            },
            {"heading": "Unknown Layout Fallback", "layout": "Nonexistent Layout Name", "bullets": ["Point"]},
        ],
        provenance=prov,
        template_bytes=_rezip(p8),
        logo_bytes=_make_png(160, 48, (0, 0, 0)),
        logo_dark_bytes=_make_png(160, 48, (255, 255, 255)),
    )
    assert any("Nonexistent Layout Name" in w for w in meta8["warnings"])
    op8 = _unzip(out8)
    assert "brand_logo1" in op8["ppt/slides/_rels/slide2.xml.rels"].decode()
    s_comp = op8["ppt/slides/slide3.xml"].decode()
    assert 'idx="1"' in s_comp and 'idx="2"' in s_comp and 'idx="3"' in s_comp and 'idx="4"' in s_comp
    s_fb = op8["ppt/slides/slide4.xml"].decode()
    assert 'type="slidenum"' in s_fb

    _, meta_clone = create_pptx(
        title="Clone Warn",
        sections=[
            {
                "clone_slide": 0,
                "heading": "Ignored Heading",
                "replacements": {"{{NO_SUCH_TOKEN}}": "Replaced"},
                "shape_updates": [{"shape_name": "MissingShape", "text": "x"}],
                "table_updates": [{"table_index": 0, "row": 9, "col": 9, "text": "x"}],
            }
        ],
        provenance=prov,
        template_bytes=_build_corporate_template(),
    )
    warns_s = " | ".join(meta_clone["warnings"])
    assert "matched 0 times" in warns_s
    assert "MissingShape" in warns_s
    assert "out of range" in warns_s
    assert "ignored non-clone fields" in warns_s

    with pytest.raises(ValueError, match="finite number"):
        mutate_pptx(
            out8,
            [{"op": "add_icon", "slide_index": 0, "icon": "target", "x_in": float("nan")}],
            provenance=prov,
        )
    with pytest.raises(ValueError, match="finite number"):
        mutate_pptx(
            out8, [{"op": "add_icon", "slide_index": 0, "icon": "target", "x_in": 10**400}], provenance=prov
        )
    clamped_mut, _ = mutate_pptx(
        out8,
        [
            {
                "op": "add_icon",
                "slide_index": 0,
                "icon": "target",
                "x_in": 1e308,
                "y_in": -1e308,
                "size_in": 1e308,
            }
        ],
        provenance=prov,
    )
    verify_office_output_invariants(clamped_mut, original_bytes=out8, fmt="pptx", expected_provenance=prov)


def test_brand_kits_masters_and_media_stay_consistent():
    """Comprehensive regressions for v2 re-audit findings N1-N6 and L1-L6."""
    from pathlib import Path

    from sandbox_mcp.office.docx.creating import create_docx
    from sandbox_mcp.office.docx.editing import mutate_docx
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme
    from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template

    prov = _prov()

    docx_b, _ = create_docx(title="Doc", sections=[{"heading": "H", "text": "Hello world"}], provenance=prov)
    dp = _unzip(docx_b)
    dp["word/_rels/document.xml.rels"] = dp["word/_rels/document.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/gone.png"/></Relationships>',
    )
    docx_stray = _rezip(dp)
    mut_d, _ = mutate_docx(
        docx_stray, [{"op": "replace_text", "find": "Hello", "replace": "Updated"}], provenance=prov
    )
    verify_office_output_invariants(mut_d, original_bytes=docx_stray, fmt="docx", expected_provenance=prov)

    pp = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    pp["ppt/media/hero%20photo.jpg"] = pp.pop("ppt/media/sample_only.jpg")
    pp["ppt/slides/_rels/slide1.xml.rels"] = (
        pp["ppt/slides/_rels/slide1.xml.rels"]
        .replace(b"../media/sample_only.jpg", b"../media/hero%20photo.jpg")
        .replace(
            b"</Relationships>",
            b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/preexisting_missing.png"/></Relationships>',
        )
    )
    pp["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = pp[
        "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    ].replace(b"../media/corp_master_logo.png", b"../media/CORP_MASTER_LOGO.PNG")
    tpl_edge = _rezip(pp)
    mut_e, _ = mutate_pptx(
        tpl_edge, [{"op": "replace_text", "find": "{{DECK_TITLE}}", "replace": "OK"}], provenance=prov
    )
    verify_office_output_invariants(mut_e, original_bytes=tpl_edge, fmt="pptx", expected_provenance=prov)
    cloned_e, _ = create_pptx(
        title="Pct", sections=[{"clone_slide": 0}], provenance=prov, template_bytes=tpl_edge
    )
    verify_office_output_invariants(cloned_e, original_bytes=tpl_edge, fmt="pptx", expected_provenance=prov)
    assert "ppt/media/hero%20photo.jpg" in _unzip(cloned_e)
    fresh_e, _ = create_pptx(
        title="NoPctOrphan",
        sections=[{"heading": "Fresh", "bullets": ["Clean"]}],
        provenance=prov,
        template_bytes=tpl_edge,
    )
    verify_office_output_invariants(fresh_e, original_bytes=tpl_edge, fmt="pptx", expected_provenance=prov)
    assert "ppt/media/hero%20photo.jpg" not in _unzip(fresh_e)

    p30 = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    extra_m_rels, extra_m_lids, extra_cts = [], [], []
    base_lay3 = p30["ppt/slideLayouts/slideLayout3.xml"]
    base_lay3_r = p30["ppt/slideLayouts/_rels/slideLayout3.xml.rels"]
    for i in range(7, 31):
        p30[f"ppt/slideLayouts/slideLayout{i}.xml"] = base_lay3.replace(
            b'name="Title and Content"', f'name="Custom Layout {i}"'.encode()
        )
        p30[f"ppt/slideLayouts/_rels/slideLayout{i}.xml.rels"] = base_lay3_r
        extra_m_rels.append(
            f'<Relationship Id="rId{20 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{i}.xml"/>'
        )
        extra_m_lids.append(f'<p:sldLayoutId id="{2147483700 + i}" r:id="rId{20 + i}"/>')
        extra_cts.append(
            f'<Override PartName="/ppt/slideLayouts/slideLayout{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        )
    p30["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = p30[
        "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    ].replace(b"</Relationships>", "".join(extra_m_rels).encode() + b"</Relationships>")
    p30["ppt/slideMasters/slideMaster1.xml"] = p30["ppt/slideMasters/slideMaster1.xml"].replace(
        b"</p:sldLayoutIdLst>", "".join(extra_m_lids).encode() + b"</p:sldLayoutIdLst>"
    )
    p30["[Content_Types].xml"] = p30["[Content_Types].xml"].replace(
        b"</Types>", "".join(extra_cts).encode() + b"</Types>"
    )
    deck30, _ = create_pptx(
        title="30 Layouts",
        sections=[{"heading": f"S{i}", "bullets": [f"Bullet {i} analytical text"]} for i in range(25)],
        provenance=prov,
        template_bytes=_rezip(p30),
    )
    insp_def = inspect_pptx(deck30)
    assert len(insp_def["slides"]) >= 20, f"default inspect starved slides: {len(insp_def['slides'])}"
    assert insp_def["template_info"]["layout_count"] == 30
    assert len(insp_def["template_info"]["layouts"]) == 30
    insp_to = inspect_pptx(deck30, template_only=True)
    assert insp_to["slides"] == [] and len(insp_to["template_info"]["layouts"]) == 30
    assert all("placeholders" in l for l in insp_to["template_info"]["layouts"])

    dark_kit = {
        "primary": "0B1220",
        "accent": "F59E0B",
        "bg": "0B1220",
        "is_dark": True,
        "footer_text": "DARK CORP CONFIDENTIAL",
        "chart_palette": ["22D3EE", "F59E0B", "A78BFA", "34D399"],
    }
    dark_deck, _ = create_pptx(
        title="Dark Brand",
        sections=[
            {"heading": "Part 1", "layout": "section", "subtitle": "Intro"},
            {"heading": "Numbers", "table": {"columns": ["A", "B"], "rows": [["x", 1]]}},
        ],
        provenance=prov,
        theme=dark_kit,
    )
    dark_mut, _ = mutate_pptx(
        dark_deck,
        [
            {"op": "add_slide", "heading": "Part 2", "layout": "section", "subtitle": "Next"},
            {
                "op": "add_slide",
                "heading": "More Numbers",
                "table": {"columns": ["A", "B"], "rows": [["y", 2]]},
            },
        ],
        provenance=prov,
    )
    verify_office_output_invariants(dark_mut, original_bytes=dark_deck, fmt="pptx", expected_provenance=prov)
    dm = _unzip(dark_mut)
    assert '<a:srgbClr val="070C15"/>' in dm["ppt/slides/slide2.xml"].decode()
    assert '<a:srgbClr val="070C15"/>' in dm["ppt/slides/slide4.xml"].decode()
    assert '<a:srgbClr val="F59E0B"/>' in dm["ppt/slides/slide4.xml"].decode()
    assert "DARK CORP CONFIDENTIAL" in dm["ppt/slides/slide5.xml"].decode()

    tpl_brand_deck, _ = create_pptx(
        title="Tpl + Brand",
        sections=[{"heading": "S1", "metrics": [{"label": "ARR", "value": "$5M"}]}],
        provenance=prov,
        template_bytes=_build_corporate_template(),
        brand={"accent": "#7C3AED", "heading_font": "Verdana", "footer_text": "ACME OVERRIDE FOOTER"},
    )
    tpl_brand_mut, _ = mutate_pptx(
        tpl_brand_deck,
        [{"op": "add_slide", "heading": "S2", "metrics": [{"label": "NRR", "value": "120%"}]}],
        provenance=prov,
    )
    tbm = _unzip(tpl_brand_mut)
    s_added = tbm["ppt/slides/slide4.xml"].decode()
    assert "7C3AED" in s_added and "ACME OVERRIDE FOOTER" in s_added

    ext_parts = _unzip(tpl_brand_deck)
    ext_parts["ppt/theme/theme1.xml"] = ext_parts["ppt/theme/theme1.xml"].replace(b"C8102E", b"16A34A")
    ext_mut, _ = mutate_pptx(
        _rezip(ext_parts),
        [
            {
                "op": "add_slide",
                "heading": "After External Edit",
                "metrics": [{"label": "EBITDA", "value": "$2M"}],
            }
        ],
        provenance=prov,
    )
    s_ext = _unzip(ext_mut)["ppt/slides/slide4.xml"].decode()
    assert "ACME OVERRIDE FOOTER" not in s_ext

    p_ms = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    p_ms["ppt/slideLayouts/slideLayout3.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="obj">'
        b'<p:cSld name="Title and Content"><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="200000"/><a:ext cx="10992000" cy="900000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="1300000"/><a:ext cx="10992000" cy="4800000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="4" name="Date"/><p:cNvSpPr/><p:nvPr><p:ph type="dt" idx="10"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="6300000"/><a:ext cx="2800000" cy="400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="5" name="Footer"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" idx="11"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="4000000" y="6300000"/><a:ext cx="4000000" cy="400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="6" name="SlideNum"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="12"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="8600000" y="6300000"/><a:ext cx="3000000" cy="400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b"</p:spTree></p:cSld></p:sldLayout>"
    )
    out_n5_reloc, meta_n5_reloc = create_pptx(
        title="Logo Reloc",
        sections=[{"heading": "Content", "bullets": ["Item 1"]}],
        provenance=prov,
        template_bytes=_rezip(p_ms),
        logo_bytes=_make_png(300, 100),
    )
    assert any("brand logo relocated" in w and "bottom_left" in w for w in meta_n5_reloc["warnings"])
    assert "BrandLogo" in _unzip(out_n5_reloc)["ppt/slides/slide3.xml"].decode()

    p_ms_full = dict(p_ms)
    p_ms_full["ppt/slideLayouts/slideLayout3.xml"] = p_ms["ppt/slideLayouts/slideLayout3.xml"].replace(
        b'x="4000000" y="6300000"/><a:ext cx="4000000"',
        b'x="600000" y="6300000"/><a:ext cx="7600000"',
    )
    out_n5, meta_n5 = create_pptx(
        title="Logo Collide",
        sections=[{"heading": "Content", "bullets": ["Item 1"]}],
        provenance=prov,
        template_bytes=_rezip(p_ms_full),
        logo_bytes=_make_png(300, 100),
    )
    assert any("brand logo omitted" in w for w in meta_n5["warnings"])
    assert "BrandLogo" not in _unzip(out_n5)["ppt/slides/slide3.xml"].decode()

    pm2 = _unzip(_build_corporate_template(is_potx=True, include_mip=True))
    pm2["ppt/changesInfos/changesInfo1.xml"] = b'<?xml version="1.0"?><chg name="PRIORCLIENT-chg"/>'
    pm2["customXml/item1.xml"] = b'<?xml version="1.0"?><p>PRIORCLIENT-sp</p>'
    pm2["ppt/tags/tag1.xml"] = (
        b'<?xml version="1.0"?><p:tagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tag name="X" val="PRIORCLIENT-tag"/></p:tagLst>'
    )
    pm2["ppt/_rels/presentation.xml.rels"] = pm2["ppt/_rels/presentation.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId23" Type="http://schemas.microsoft.com/office/2016/11/relationships/changesInfo" Target="changesInfos/changesInfo1.xml"/>'
        b'<Relationship Id="rId24" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'
        b'<Relationship Id="rId25" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags" Target="tags/tag1.xml"/></Relationships>',
    )
    pm2["ppt/presentation.xml"] = pm2["ppt/presentation.xml"].replace(
        b"</p:presentation>",
        b'<p:custDataLst><p:tags r:id="rId25"/></p:custDataLst></p:presentation>',
    )
    out_n6, _ = create_pptx(
        title="Clean N6",
        sections=[{"heading": "H", "bullets": ["x"]}],
        provenance=prov,
        template_bytes=_rezip(pm2),
    )
    verify_office_output_invariants(out_n6, original_bytes=_rezip(pm2), fmt="pptx", expected_provenance=prov)
    on6 = _unzip(out_n6)
    assert not any(b"PRIORCLIENT" in v for v in on6.values())
    assert "custDataLst" not in on6["ppt/presentation.xml"].decode()

    pl1 = _unzip(_build_corporate_template())
    pl1["ppt/slideLayouts/slideLayout5.xml"] = pl1["ppt/slideLayouts/slideLayout5.xml"].replace(
        b"<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>",
        b'<p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>',
    )
    cat_l1 = inspect_pptx_template(pl1)
    to_l1 = next(l for l in cat_l1.layouts if l.name == "Title Only")
    assert to_l1.bg_hex == "102030"

    pl4 = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    pl4["ppt/slides/slide2.xml"] = pl4["ppt/slides/slide1.xml"].replace(b"{{DECK_TITLE}}", b"Target Slide")
    pl4["ppt/slides/_rels/slide2.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/sample_only.jpg"/></Relationships>'
    )
    pl4["ppt/slides/_rels/slide1.xml.rels"] = pl4["ppt/slides/_rels/slide1.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/></Relationships>',
    )
    pl4["ppt/slides/slide1.xml"] = pl4["ppt/slides/slide1.xml"].replace(
        b'<a:rPr lang="en-US"/>',
        b'<a:rPr lang="en-US"><a:hlinkClick r:id="rId5" action="ppaction://hlinksldjump"/></a:rPr>',
    )
    pl4["ppt/presentation.xml"] = pl4["ppt/presentation.xml"].replace(
        b"</p:sldIdLst>", b'<p:sldId id="257" r:id="rId3"/></p:sldIdLst>'
    )
    pl4["ppt/_rels/presentation.xml.rels"] = pl4["ppt/_rels/presentation.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>',
    )
    pl4["[Content_Types].xml"] = pl4["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>',
    )
    dup_l4, _ = mutate_pptx(_rezip(pl4), [{"op": "duplicate_slide", "slide_index": 0}], provenance=prov)
    verify_office_output_invariants(dup_l4, original_bytes=_rezip(pl4), fmt="pptx", expected_provenance=prov)
    assert "hlinkClick" in _unzip(dup_l4)["ppt/slides/slide3.xml"].decode()

    pl5 = _unzip(_build_corporate_template())
    pl5["ppt/slideLayouts/slideLayout6.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="picTx">'
        b'<p:cSld name="Picture with Caption"><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="600000"/><a:ext cx="3600000" cy="1400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Cap"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="2"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="2200000"/><a:ext cx="3600000" cy="3600000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="4" name="Pic"/><p:cNvSpPr/><p:nvPr><p:ph type="pic" idx="1"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="5000000" y="600000"/><a:ext cx="6400000" cy="5200000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b"</p:spTree></p:cSld></p:sldLayout>"
    )
    cat_l5 = inspect_pptx_template(pl5)
    pic_l5 = next(l for l in cat_l5.layouts if l.name == "Picture with Caption")
    assert pic_l5.content_box[0] >= 4_200_000

    bundled_ttf = (
        Path(__file__).resolve().parents[3]
        / "services"
        / "sandbox-mcp"
        / "src"
        / "sandbox_mcp"
        / "fonts"
        / "DejaVuSans.ttf"
    )
    if bundled_ttf.exists():
        fbytes = bundled_ttf.read_bytes()
        th = resolve_theme("institutional")
        ch = {
            "type": "bar",
            "title": "FontTest",
            "labels": ["A", "B"],
            "series": [{"name": "s", "values": [1, 2]}],
        }
        imgs_f = [
            _render_chart_png(ch, 5_000_000, 3_000_000, th, custom_fonts=[("Brand.ttf", fbytes)])
            for _ in range(3)
        ]
        assert all(imgs_f) and imgs_f[0] == imgs_f[1] == imgs_f[2]
