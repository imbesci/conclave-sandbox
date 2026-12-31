from __future__ import annotations

import pytest
from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx
from sandbox_mcp.pptx_builder.themes import THEMES

from tests.office.corporate_decks.helpers import (
    _build_corporate_template,
    _make_jpeg,
    _make_png,
    _prov,
    _rezip,
    _unzip,
)


def test_internal_slide_links_custom_shows_sections_and_no_dangling_parts():
    """H2 + Low: cloning slides with internal slide links, <p:custShowLst>, and <p14:sectionLst>
    must produce zero dangling rels and zero empty <p:ext>; verify_office_output_invariants must reject dangling rels."""
    prov = _prov()

    parts = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    parts["ppt/slides/slide2.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        b"<p:cSld><p:spTree>"
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        b'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Agenda"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="600000" y="1000000"/><a:ext cx="5000000" cy="600000"/></a:xfrm></p:spPr>'
        b'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US">'
        b'<a:hlinkClick r:id="rId3" action="ppaction://hlinksldjump"/>'
        b"</a:rPr><a:t>Jump to Cover</a:t></a:r></a:p></p:txBody></p:sp>"
        b"</p:spTree></p:cSld></p:sld>"
    )
    parts["ppt/slides/_rels/slide2.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout3.xml"/>'
        b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide1.xml"/>'
        b"</Relationships>"
    )
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>',
    )
    parts["ppt/_rels/presentation.xml.rels"] = parts["ppt/_rels/presentation.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>',
    )
    parts["ppt/presentation.xml"] = (
        parts["ppt/presentation.xml"]
        .replace(
            b"</p:sldIdLst>",
            b'<p:sldId id="257" r:id="rId3"/></p:sldIdLst>'
            b'<p:custShowLst><p:custShow name="Exec" id="0"><p:sldLst><p:sld r:id="rId2"/></p:sldLst></p:custShow></p:custShowLst>',
        )
        .replace(
            b"</p:presentation>",
            b'<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
            b'<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
            b'<p14:section name="Intro" id="{11111111-1111-1111-1111-111111111111}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section>'
            b"</p14:sectionLst></p:ext></p:extLst></p:presentation>",
        )
    )
    tpl = _rezip(parts)

    out, meta = create_pptx(
        title="Clean Deck",
        sections=[{"clone_slide": 1}],
        provenance=prov,
        template_bytes=tpl,
    )
    assert meta["slide_count"] == 2
    verify_office_output_invariants(out, original_bytes=tpl, fmt="pptx", expected_provenance=prov)
    out_parts = _unzip(out)
    pres_xml = out_parts["ppt/presentation.xml"].decode()
    assert "custShowLst" not in pres_xml
    assert "<p:ext " not in pres_xml and "sectionLst" not in pres_xml
    for k, v in out_parts.items():
        if k.startswith("ppt/slides/_rels/"):
            assert "slide1.xml" not in v.decode()

    broken = dict(out_parts)
    first_srel = next(k for k in broken if k.startswith("ppt/slides/_rels/"))
    broken[first_srel] = broken[first_srel].replace(
        b"</Relationships>",
        b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide999.xml"/></Relationships>',
    )
    with pytest.raises(ValueError, match="dangling relationship"):
        verify_office_output_invariants(_rezip(broken), fmt="pptx", expected_provenance=prov)


@pytest.mark.parametrize("preset", ["institutional", "midnight", "forest", "burgundy", "cobalt_dark"])
def test_add_slide_preserves_builtin_themes(preset: str):
    """H3: mutate_pptx(add_slide) on Conclave decks must inherit exact deck bg & accent without swapping."""
    prov = _prov()
    base, _ = create_pptx(
        title=f"{preset} deck",
        sections=[{"heading": "Initial", "bullets": ["Point A", "Point B"]}],
        provenance=prov,
        theme=preset,
    )
    mut, meta = mutate_pptx(
        base,
        [{"op": "add_slide", "heading": "Added Slide", "bullets": ["New insight"]}],
        provenance=prov,
    )
    assert meta["slide_count"] == 3
    verify_office_output_invariants(mut, original_bytes=base, fmt="pptx", expected_provenance=prov)
    p = _unzip(mut)
    s3 = p["ppt/slides/slide3.xml"].decode()
    expected = THEMES[preset]
    assert f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{expected.bg}"/>' in s3
    assert f'<a:srgbClr val="{expected.accent}"/>' in s3


def test_template_client_metadata_stripped_while_protection_labels_preserved():
    """M2: create_pptx from a corporate template must strip prior client thumbnail, app.xml,
    dc:creator, and commentAuthors.xml while still preserving Purview MIP metadata."""
    prov = _prov()
    parts = _unzip(_build_corporate_template(is_potx=False, zero_slides=False, include_mip=True))
    parts["docProps/thumbnail.jpeg"] = _make_jpeg(80, 60, (255, 0, 0))
    parts["docProps/app.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        b"<Company>Prior Secret Client LLC</Company><Manager>Jane Prior</Manager></Properties>"
    )
    parts["docProps/core.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        b'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Prior Banker</dc:creator></cp:coreProperties>'
    )
    parts["ppt/commentAuthors.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        b'<p:cmAuthor id="0" name="Prior Reviewer" initials="PR" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>'
    )
    parts["_rels/.rels"] = parts["_rels/.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/>'
        b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        b'<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>',
    )
    parts["ppt/_rels/presentation.xml.rels"] = parts["ppt/_rels/presentation.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/></Relationships>',
    )
    tpl = _rezip(parts)

    out, _ = create_pptx(
        title="Fresh Deliverable",
        sections=[{"heading": "New Content", "bullets": ["Fresh point"]}],
        provenance=prov,
        template_bytes=tpl,
    )
    verify_office_output_invariants(out, original_bytes=tpl, fmt="pptx", expected_provenance=prov)
    op = _unzip(out)
    assert "docProps/thumbnail.jpeg" not in op
    assert "docProps/app.xml" not in op
    assert "ppt/commentAuthors.xml" not in op
    assert "Prior Banker" not in op["docProps/core.xml"].decode()
    assert "Conclave Verified Sandbox" in op["docProps/core.xml"].decode()
    assert "docMetadata/LabelInfo.xml" in op
    assert "MSIP_Label_corp_Enabled" in op["docProps/custom.xml"].decode()


def test_replace_image_purges_old_media_links_and_crop():
    """M3: replace_image must remove old rels, prune unreferenced old media, strip svgBlip/imgProps/r:link, and clear srcRect."""
    prov = _prov()

    parts = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    parts["ppt/media/secret_vec.svg"] = b"<svg xmlns='http://www.w3.org/2000/svg'/>"
    parts["ppt/slides/_rels/slide1.xml.rels"] = parts["ppt/slides/_rels/slide1.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/secret_vec.svg"/></Relationships>',
    )
    parts["ppt/slides/slide1.xml"] = parts["ppt/slides/slide1.xml"].replace(
        b'<a:blip r:embed="rId2"/>',
        b'<a:blip r:embed="rId2" r:link="rId2"><a:extLst>'
        b'<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
        b'<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId3"/>'
        b'</a:ext></a:extLst></a:blip><a:srcRect l="25000" t="10000" r="25000" b="10000"/>',
    )
    deck = _rezip(parts)
    replacement = _make_png(120, 80, (10, 180, 90))
    mut, _ = mutate_pptx(
        deck,
        [{"op": "replace_image", "slide_index": 0, "shape_name": "HeroPhoto", "image_bytes": replacement}],
        provenance=prov,
    )
    verify_office_output_invariants(mut, fmt="pptx", expected_provenance=prov)
    mp = _unzip(mut)
    assert "ppt/media/sample_only.jpg" not in mp
    assert "ppt/media/secret_vec.svg" not in mp
    s1 = mp["ppt/slides/slide1.xml"].decode()
    assert "svgBlip" not in s1
    assert "r:link=" not in s1
    assert "srcRect" not in s1


def test_macro_template_sanitizer_content_types():
    """M4: Word .dotm and Excel .xltm macro templates must downgrade to Word/Excel main ContentTypes, never PPTX."""
    from sandbox_mcp.office.docx.creating import create_docx
    from sandbox_mcp.office.docx.editing import mutate_docx
    from sandbox_mcp.office.xlsx.creating import create_xlsx
    from sandbox_mcp.office.xlsx.editing import mutate_xlsx

    prov = _prov()
    docx_b, _ = create_docx(title="Word Tpl", sections=[{"heading": "H", "text": "Body"}], provenance=prov)
    dp = _unzip(docx_b)
    dp["[Content_Types].xml"] = dp["[Content_Types].xml"].replace(
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        b"application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
    )
    dotm = _rezip(dp)
    mut_d, _ = mutate_docx(
        dotm, [{"op": "replace_text", "find": "Body", "replace": "Updated"}], provenance=prov
    )
    verify_office_output_invariants(mut_d, fmt="docx", expected_provenance=prov)
    ct_d = _unzip(mut_d)["[Content_Types].xml"].decode()
    assert "wordprocessingml.document.main+xml" in ct_d
    assert "presentationml" not in ct_d

    xlsx_b, _ = create_xlsx(
        title="XL Tpl", tables=[{"name": "Summary", "columns": ["A"], "rows": [[1]]}], provenance=prov
    )
    xp = _unzip(xlsx_b)
    xp["[Content_Types].xml"] = xp["[Content_Types].xml"].replace(
        b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        b"application/vnd.ms-excel.template.macroEnabled.main+xml",
    )
    xltm = _rezip(xp)
    mut_x, _ = mutate_xlsx(xltm, [{"op": "set_cell", "cell": "A2", "value": 2}], provenance=prov)
    verify_office_output_invariants(mut_x, fmt="xlsx", expected_provenance=prov)
    ct_x = _unzip(mut_x)["[Content_Types].xml"].decode()
    assert "spreadsheetml.sheet.main+xml" in ct_x
    assert "presentationml" not in ct_x
