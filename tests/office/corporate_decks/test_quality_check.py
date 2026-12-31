from __future__ import annotations

import io

from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx

from tests.office.corporate_decks.helpers import _prov, _rezip, _unzip


def test_pptx_qa_engine_detects_defects_and_preview_renders_images():
    """Verify `audit_pptx_layout` catches overlap/overflow/out-of-bounds/invisible-accent/contrast bugs
    and `preview_pptx_slides` renders valid PNG/JPEG images + QA report offline."""
    import base64

    from sandbox_mcp.office.pptx.previewing import preview_pptx_slides
    from sandbox_mcp.pptx_qa.layout_audit import audit_pptx_layout

    prov = _prov()
    clean_bytes, clean_meta = create_pptx(
        title="Clean Executive Deck",
        subtitle="Visual QA Verification",
        theme="midnight",
        sections=[
            {
                "kicker": "SUMMARY",
                "heading": "Quarterly Performance Overview",
                "metrics": [
                    {"label": "Revenue", "value": "$410M", "delta": "+14% YoY", "tone": "positive"},
                    {"label": "EBITDA", "value": "$118M", "delta": "28.8% margin"},
                ],
                "bullets": [
                    "**Growth:** Strong enterprise bookings.",
                    "**Margin:** Operating leverage improved.",
                ],
                "callout": {"title": "Outlook", "text": "FY27 guidance raised by 5%.", "tone": "positive"},
            }
        ],
        provenance=prov,
    )
    assert clean_meta["qa"]["passed"] is True
    assert clean_meta["qa"]["score"] == 100

    prev = preview_pptx_slides(clean_bytes, slides=[0, 1], width_px=960)
    assert prev["slide_count"] == 2
    assert prev["rendered_indices"] == [0, 1]
    assert prev["qa"]["score"] == 100
    assert len(prev["images"]) == 2
    for im in prev["images"]:
        assert im["width_px"] == 960 and im["height_px"] == 540
        assert im["mime_type"] in ("image/png", "image/jpeg")
        raw = base64.b64decode(im["data_b64"])
        assert raw.startswith((b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff"))

    bad_parts = _unzip(clean_bytes)
    bad_s2 = bad_parts["ppt/slides/slide2.xml"].decode()
    defects_xml = (
        '<p:sp><p:nvSpPr><p:cNvPr id="901" name="BadOverflow"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="600000" y="6200000"/><a:ext cx="2500000" cy="400000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>'
        '<a:p><a:r><a:rPr lang="en-US" sz="4800" b="1"><a:solidFill><a:srgbClr val="0D1426"/></a:solidFill></a:rPr>'
        "<a:t>MASSIVE OVERFLOWING COLLIDING HEADLINE TEXT BEYOND SLIDE BOTTOM</a:t></a:r></a:p></p:txBody></p:sp>"
        '<p:sp><p:nvSpPr><p:cNvPr id="902" name="StepBar_Invisible"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="800000" y="1500000"/><a:ext cx="1500000" cy="42000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="131C31"/></a:solidFill></p:spPr>'
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"
    )
    bad_parts["ppt/slides/slide2.xml"] = bad_s2.replace("</p:spTree>", defects_xml + "</p:spTree>").encode()
    bad_qa = audit_pptx_layout(bad_parts)
    codes = {iss["code"] for iss in bad_qa["issues"]}
    assert bad_qa["passed"] is False
    assert bad_qa["high_count"] >= 2
    assert {"text_overflow", "out_of_bounds", "low_contrast", "invisible_accent"} <= codes


def test_text_box_order_quality_check_accuracy_and_theme_detection():
    """Verify every v1 audit finding (H2, H3a-e, M1-M4, L1-L2, L7):
    - H2: normAutofit strictly precedes scene3d/sp3d/flatTx/extLst and follows prstTxWarp
    - H3: mismatched master footer idx, duplicate master text, mixed run sizes, showMasterSp='0', mutate QA scoping
    - M1: 100x picture bounds, extreme tall canvas, 49MP PNG bomb
    - M2: 30-row overflowing table flagged as out_of_bounds
    - M3: unicode digit lIns='²' and high-shape-count slide do not crash or time out
    - M4: dark explicit cover + light inherited content slides with saturated blue shape keep beige bg & neutral surface
    - L2: malformed custGeom w='abc' does not abort preview
    - L7: all 7 built-in presets score 100/100 with 5-stage process timeline + date labels.
    """
    import re
    import time

    from lxml import etree as LET
    from PIL import Image
    from sandbox_mcp.pptx_builder.theme_choice import theme_from_template_catalog
    from sandbox_mcp.pptx_builder.themes import THEMES
    from sandbox_mcp.pptx_qa.layout_audit import audit_pptx_layout
    from sandbox_mcp.pptx_render.slides import render_pptx_slides
    from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template
    from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P

    prov = _prov()

    full_sections = [
        {
            "heading": "Executive Summary",
            "kicker": "OVERVIEW",
            "bullets": ["**Revenue:** up 12% YoY", "Costs held flat across desks"],
            "callout": {
                "title": "Decision",
                "text": "Approve revised Q1 risk budget.",
                "tone": "positive",
                "icon": "check_circle",
            },
        },
        {"layout": "section", "heading": "Roadmap", "subtitle": "Key delivery milestones"},
        {
            "heading": "Execution Timeline",
            "layout": "process",
            "steps": [
                {"date": "Q1", "heading": "Design", "text": "Agree scope"},
                {"date": "Q2", "heading": "Build", "bullets": ["Risk engine", "Booking"]},
                {"date": "Q3", "heading": "Pilot", "text": "Two desks"},
                {"date": "Q4", "heading": "Roll out", "text": "All desks"},
                {"date": "2028", "heading": "Review", "text": "Committee review"},
            ],
        },
    ]
    for pname in THEMES:
        _pb, pmeta = create_pptx(
            title="Preset Check", subtitle="IC", sections=full_sections, theme=pname, provenance=prov
        )
        assert pmeta["qa"]["score"] == 100 and pmeta["qa"]["passed"] is True, (pname, pmeta["qa"])

    b0, _ = create_pptx(
        title="T", sections=[{"heading": "Short", "text": "Original short text"}], provenance=prov
    )
    p0 = _unzip(b0)
    s2 = LET.fromstring(p0["ppt/slides/slide2.xml"])
    for sp in s2.findall(f".//{{{_NS_P}}}sp"):
        if "Original short text" in "".join(t.text or "" for t in sp.findall(f".//{{{_NS_A}}}t")):
            ext = sp.find(f".//{{{_NS_A}}}xfrm/{{{_NS_A}}}ext")
            assert ext is not None
            ext.set("cy", "450000")
            bp = sp.find(f"{{{_NS_P}}}txBody/{{{_NS_A}}}bodyPr")
            assert bp is not None
            LET.SubElement(bp, f"{{{_NS_A}}}prstTxWarp", {"prst": "textNoShape"})
            LET.SubElement(bp, f"{{{_NS_A}}}scene3d")
            LET.SubElement(bp, f"{{{_NS_A}}}sp3d")
            LET.SubElement(bp, f"{{{_NS_A}}}extLst")
    p0["ppt/slides/slide2.xml"] = LET.tostring(s2, xml_declaration=True, encoding="UTF-8", standalone=True)
    b_h2, _ = mutate_pptx(
        _rezip(p0),
        [
            {
                "op": "replace_text",
                "find": "Original short text",
                "replace": "Very long replacement text " * 40,
            }
        ],
        provenance=prov,
    )
    order_rank = {
        "prstTxWarp": 0,
        "noAutofit": 1,
        "normAutofit": 1,
        "spAutoFit": 1,
        "scene3d": 2,
        "sp3d": 3,
        "flatTx": 3,
        "extLst": 4,
    }
    saw_autofit_with_3d = False
    for n, raw in _unzip(b_h2).items():
        if n.startswith("ppt/") and n.endswith(".xml"):
            rt = LET.fromstring(raw)
            for bp in rt.iter(f"{{{_NS_A}}}bodyPr"):
                tags = [c.tag.rsplit("}", 1)[-1] for c in bp if isinstance(c.tag, str)]
                ranks = [order_rank.get(t, 99) for t in tags]
                assert ranks == sorted(ranks) and 99 not in ranks, (n, tags)
                if "normAutofit" in tags and "scene3d" in tags and "prstTxWarp" in tags:
                    saw_autofit_with_3d = True
    assert saw_autofit_with_3d, "H2 test must trigger normAutofit alongside prstTxWarp and scene3d"

    p_h3 = _unzip(b0)
    m1 = p_h3["ppt/slideMasters/slideMaster1.xml"].decode()
    m1_extra = (
        '<p:sp><p:nvSpPr><p:cNvPr id="701" name="MasterFooterPh"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" idx="3"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="600000" y="6400000"/><a:ext cx="3000000" cy="300000"/></a:xfrm></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1000"/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="702" name="MasterBrand"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="8000000" y="6400000"/><a:ext cx="3000000" cy="300000"/></a:xfrm></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000"/><a:t>ACME CORP</a:t></a:r></a:p></p:txBody></p:sp>'
    )
    p_h3["ppt/slideMasters/slideMaster1.xml"] = m1.replace("</p:spTree>", m1_extra + "</p:spTree>").encode()
    s2_root = LET.fromstring(p_h3["ppt/slides/slide2.xml"])
    sp_tree_h3 = s2_root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    assert sp_tree_h3 is not None
    for ch in list(sp_tree_h3):
        if ch.tag.endswith(("}sp", "}pic", "}graphicFrame")):
            sp_tree_h3.remove(ch)
    s2_extra = (
        f'<p:sp xmlns:p="{_NS_P}" xmlns:a="{_NS_A}"><p:nvSpPr><p:cNvPr id="801" name="SlideFooterPh"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" idx="11"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="600000" y="6400000"/><a:ext cx="3000000" cy="260000"/></a:xfrm></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Footer line fits at 10pt</a:t></a:r></a:p></p:txBody></p:sp>'
    )
    s2_extra_2 = (
        f'<p:sp xmlns:p="{_NS_P}" xmlns:a="{_NS_A}"><p:nvSpPr><p:cNvPr id="802" name="DupBrand"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="8000000" y="6400000"/><a:ext cx="3000000" cy="300000"/></a:xfrm></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000"/><a:t>ACME CORP</a:t></a:r></a:p></p:txBody></p:sp>'
    )
    s2_extra_3 = (
        f'<p:sp xmlns:p="{_NS_P}" xmlns:a="{_NS_A}"><p:nvSpPr><p:cNvPr id="803" name="MixedRuns"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="640000" y="3400000"/><a:ext cx="9000000" cy="700000"/></a:xfrm></p:spPr>'
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
        '<a:r><a:rPr sz="3200" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>$9.5M </a:t></a:r>'
        '<a:r><a:rPr sz="1400"><a:solidFill><a:srgbClr val="334155"/></a:solidFill></a:rPr><a:t>captured of Q1 trading pipeline across three desks</a:t></a:r>'
        "</a:p></p:txBody></p:sp>"
    )
    for frag in (s2_extra, s2_extra_2, s2_extra_3):
        sp_tree_h3.append(LET.fromstring(frag.encode()))
    p_h3["ppt/slides/slide2.xml"] = LET.tostring(
        s2_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    qa_h3 = audit_pptx_layout(p_h3, slide_indices=[1])
    assert qa_h3["high_count"] == 0, qa_h3

    p_h3["ppt/slideLayouts/slideLayout1.xml"] = (
        p_h3["ppt/slideLayouts/slideLayout1.xml"]
        .decode()
        .replace("<p:sldLayout ", '<p:sldLayout showMasterSp="0" ', 1)
        .encode()
    )
    qa_h3d = audit_pptx_layout(p_h3, slide_indices=[1])
    assert not any("master:" in i["shape"] for i in qa_h3d["issues"])

    p_scope = _unzip(b0)
    bad_s1 = (
        p_scope["ppt/slides/slide1.xml"]
        .decode()
        .replace(
            "</p:spTree>",
            '<p:sp><p:nvSpPr><p:cNvPr id="950" name="PreExistingOOB"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="600000" y="6700000"/><a:ext cx="4000000" cy="900000"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>Untouched OOB</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>',
        )
    )
    p_scope["ppt/slides/slide1.xml"] = bad_s1.encode()
    _, m_scope = mutate_pptx(
        _rezip(p_scope),
        [{"op": "replace_text", "slide_index": 1, "find": "Short", "replace": "Updated"}],
        provenance=prov,
    )
    assert m_scope["qa"].get("audited_slides") == [1]
    assert m_scope["qa"]["passed"] is True and m_scope["qa"]["high_count"] == 0

    _, mt = create_pptx(
        title="T",
        sections=[
            {
                "heading": "Big Table",
                "table": {"columns": ["Item", "Val"], "rows": [[f"Row {i}", str(i)] for i in range(30)]},
            }
        ],
        provenance=prov,
    )
    assert mt["qa"]["passed"] is False
    assert any(i["code"] == "out_of_bounds" and i["severity"] == "high" for i in mt["qa"]["issues"])

    p_m3 = _unzip(b0)
    s2_m3 = LET.fromstring(p_m3["ppt/slides/slide2.xml"])
    for bp in s2_m3.findall(f".//{{{_NS_A}}}bodyPr"):
        bp.set("lIns", "²")
    p_m3["ppt/slides/slide2.xml"] = LET.tostring(
        s2_m3, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    _, mm3 = mutate_pptx(
        _rezip(p_m3), [{"op": "replace_text", "find": "Short", "replace": "Safe"}], provenance=prov
    )
    assert mm3["qa"]["passed"] is True

    p_perf = _unzip(b0)
    s2p = LET.fromstring(p_perf["ppt/slides/slide2.xml"])
    stree = s2p.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    assert stree is not None
    proto = stree.find(f"{{{_NS_P}}}sp")
    assert proto is not None
    proto_b = LET.tostring(proto)
    for _ in range(2000):
        stree.append(LET.fromstring(proto_b))
    p_perf["ppt/slides/slide2.xml"] = LET.tostring(
        s2p, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    t0 = time.monotonic()
    audit_pptx_layout(p_perf)
    assert time.monotonic() - t0 < 5.0

    tiny_png = io.BytesIO()
    Image.new("RGB", (12, 12), (180, 40, 40)).save(tiny_png, "PNG")
    b_img, _ = mutate_pptx(
        b0,
        [
            {
                "op": "add_image",
                "slide_index": 1,
                "image_bytes": tiny_png.getvalue(),
                "x_in": 1,
                "y_in": 1,
                "width_in": 4,
                "height_in": 3,
            }
        ],
        provenance=prov,
    )
    p_pic = _unzip(b_img)
    spic = LET.fromstring(p_pic["ppt/slides/slide2.xml"])
    for pic in spic.findall(f".//{{{_NS_P}}}pic"):
        ext = pic.find(f".//{{{_NS_A}}}xfrm/{{{_NS_A}}}ext")
        if ext is not None:
            ext.set("cx", str(12_192_000 * 100))
            ext.set("cy", str(6_858_000 * 100))
    p_pic["ppt/slides/slide2.xml"] = LET.tostring(
        spic, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    r100 = render_pptx_slides(_rezip(p_pic))
    assert len(r100["images"]) == 2

    p_tall = _unzip(b0)
    pres = LET.fromstring(p_tall["ppt/presentation.xml"])
    sz = pres.find(f"{{{_NS_P}}}sldSz")
    assert sz is not None
    sz.set("cx", "1000000")
    sz.set("cy", "50000000")
    p_tall["ppt/presentation.xml"] = LET.tostring(
        pres, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    rtall = render_pptx_slides(_rezip(p_tall))
    assert rtall["images"][0]["height_px"] <= 1800
    assert len(rtall["images"][0]["data_b64"]) <= 450_000

    bomb_buf = io.BytesIO()
    Image.new("L", (7000, 7000), 128).save(bomb_buf, "PNG")
    p_bomb = _unzip(b_img)
    for k in list(p_bomb):
        if k.startswith("ppt/media/"):
            p_bomb[k] = bomb_buf.getvalue()
    rbomb = render_pptx_slides(_rezip(p_bomb))
    assert len(rbomb["images"]) == 2

    p_bad = _unzip(b0)
    p_bad["ppt/slides/slide1.xml"] = (
        p_bad["ppt/slides/slide1.xml"]
        .decode()
        .replace(
            "</p:spTree>",
            '<p:sp><p:nvSpPr><p:cNvPr id="999" name="BadCust"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>'
            '<a:custGeom><a:pathLst><a:path w="abc" h="xyz"><a:moveTo><a:pt x="nope" y="0"/></a:moveTo>'
            '<a:lnTo><a:pt x="100" y="100"/></a:lnTo></a:path></a:pathLst></a:custGeom>'
            '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp></p:spTree>',
        )
        .encode()
    )
    assert len(render_pptx_slides(_rezip(p_bad))["images"]) == 2

    b_m4, _ = create_pptx(
        title="Cover",
        sections=[{"heading": "Content 1", "text": "Body 1"}, {"heading": "Content 2", "text": "Body 2"}],
        provenance=prov,
    )
    p_m4 = _unzip(b_m4)
    p_m4["ppt/slideMasters/slideMaster1.xml"] = (
        p_m4["ppt/slideMasters/slideMaster1.xml"]
        .decode()
        .replace(
            "<p:spTree>",
            '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="DFC7AB"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>',
            1,
        )
        .encode()
    )
    p_m4["ppt/slides/slide1.xml"] = re.sub(
        r"<p:bg>.*?</p:bg>",
        '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="7B5325"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>',
        p_m4["ppt/slides/slide1.xml"].decode(),
        flags=re.DOTALL,
    ).encode()
    for sp_k in ("ppt/slides/slide2.xml", "ppt/slides/slide3.xml"):
        p_m4[sp_k] = re.sub(r"<p:bg>.*?</p:bg>", "", p_m4[sp_k].decode(), flags=re.DOTALL).encode()
    cat_m4 = inspect_pptx_template(p_m4)
    assert cat_m4.detected_slide_bg == "DFC7AB"
    assert cat_m4.detected_surface_hex != "2563EB"
    thm_m4 = theme_from_template_catalog(cat_m4)
    assert thm_m4.bg == "DFC7AB" and thm_m4.surface != "2563EB"

    from sandbox_mcp.pptx_qa.text_size import _extract_placeholder_default_style
    from sandbox_mcp.tools.worker_results import _sanitize_qa_report

    lay_sib = LET.fromstring(
        f'<p:sldLayout xmlns:p="{_NS_P}" xmlns:a="{_NS_A}"><p:cSld><p:spTree>'
        '<p:sp><p:nvSpPr><p:cNvPr id="10" name="BodyMain"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="11" name="SidebarDark"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="14"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="6000" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>'
        "</p:spTree></p:cSld></p:sldLayout>".encode()
    )
    mas_sib = LET.fromstring(
        f'<p:sldMaster xmlns:p="{_NS_P}" xmlns:a="{_NS_A}"><p:cSld><p:spTree>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="MasterBody"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1800"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="MasterFtr"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" idx="3"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>'
        "</p:spTree></p:cSld></p:sldMaster>".encode()
    )
    sz_m, b_m, algn_m, fg_m = _extract_placeholder_default_style(
        lay_sib, mas_sib, "body", "1", scale=1.0, clr_scheme={}, clr_map={}
    )
    assert (sz_m, b_m, algn_m, fg_m) == (1800, False, "l", "112233")
    sz_f, _, _, _ = _extract_placeholder_default_style(
        lay_sib, mas_sib, "ftr", "11", scale=1.0, clr_scheme={}, clr_map={}
    )
    assert sz_f == 1200

    b_tbl, _ = create_pptx(
        title="T",
        sections=[
            {
                "heading": "Tbl",
                "table": {"columns": ["Col A", "Col B"], "rows": [[f"R{i}", "short"] for i in range(9)]},
            }
        ],
        provenance=prov,
    )
    _, m_tbl_grow = mutate_pptx(
        b_tbl,
        [
            {
                "op": "update_table_cell",
                "slide_index": 1,
                "row": r,
                "col": 1,
                "text": "Long cell overflow text " * 25,
            }
            for r in range(1, 9)
        ],
        provenance=prov,
    )
    assert m_tbl_grow["qa"]["passed"] is False
    assert any(i["code"] == "out_of_bounds" and i["severity"] == "high" for i in m_tbl_grow["qa"]["issues"])

    p_cmt = _unzip(b0)
    p_cmt["ppt/slideLayouts/slideLayout1.xml"] = (
        p_cmt["ppt/slideLayouts/slideLayout1.xml"]
        .decode()
        .replace("</p:spTree>", "<!-- layout comment --></p:spTree>")
        .encode()
    )
    p_cmt["ppt/slides/slide2.xml"] = (
        p_cmt["ppt/slides/slide2.xml"]
        .decode()
        .replace("<a:p>", "<a:p><!-- para comment -->", 1)
        .replace('lIns="91440"', f'lIns="{"9" * 400}"', 1)
        .encode()
    )
    rcmt = render_pptx_slides(_rezip(p_cmt))
    assert len(rcmt["images"]) == 2
    assert rcmt["qa"].get("skipped") is not True

    p_alpha = _unzip(b0)
    p_alpha["ppt/slideMasters/slideMaster1.xml"] = (
        p_alpha["ppt/slideMasters/slideMaster1.xml"]
        .decode()
        .replace(
            "</p:spTree>",
            '<p:sp><p:nvSpPr><p:cNvPr id="770" name="MasterNote"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="640000" y="6400000"/><a:ext cx="3000000" cy="300000"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000"/><a:t>MASTER FOOTER</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>',
        )
        .encode()
    )
    p_alpha["ppt/slides/slide2.xml"] = (
        p_alpha["ppt/slides/slide2.xml"]
        .decode()
        .replace(
            "</p:spTree>",
            '<p:sp><p:nvSpPr><p:cNvPr id="771" name="GhostPanel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="5000"/></a:srgbClr></a:solidFill></p:spPr></p:sp></p:spTree>',
        )
        .encode()
    )
    qa_alpha = audit_pptx_layout(p_alpha, slide_indices=[1])
    assert any(i["code"] == "text_overlap" and "MasterNote" in i["shape"] for i in qa_alpha["issues"])

    san = _sanitize_qa_report(
        {
            "score": float("nan"),
            "slide_count": float("inf"),
            "issues": [{"slide_index": -5, "severity": "high", "code": "x", "shape": "s", "detail": "d"}],
        }
    )
    assert (
        san is not None
        and san["score"] == 100
        and san["slide_count"] == 0
        and san["issues"][0]["slide_index"] == 0
    )
