from __future__ import annotations

import pytest
from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx

from tests.office.corporate_decks.helpers import (
    _build_corporate_template,
    _build_pack_with_accessible_icon_sheet,
    _prov,
    _rezip,
    _unzip,
)


def test_accessible_corporate_icon_harvesting_and_cloning():
    from sandbox_mcp.office.pptx.previewing import inspect_pptx_template_bytes
    from sandbox_mcp.pptx_templates.icon_search import search_harvested_icons

    prov = _prov()
    pack_bytes = _build_pack_with_accessible_icon_sheet()

    cat_dict = inspect_pptx_template_bytes(pack_bytes, filename="Acme_Pack.potx")
    assert cat_dict["icon_count"] == 3
    by_id = {ic["id"]: ic for ic in cat_dict["icons"]}
    assert set(by_id) == {"supply_chain", "cyber_shield", "esg_sustainability_leaf"}
    assert by_id["supply_chain"]["kind"] == "vector_group"
    assert "logistics" in by_id["supply_chain"]["alt_text"].lower()
    assert by_id["cyber_shield"]["kind"] == "svg_picture"
    assert by_id["esg_sustainability_leaf"]["kind"] == "vector_shape"
    assert any(s.get("is_icon_sheet") and s.get("icon_count") == 3 for s in cat_dict["sample_slides"])

    hits = search_harvested_icons(cat_dict["icons"], "logistics truck")
    assert hits and hits[0]["id"] == "supply_chain"

    out, meta = create_pptx(
        title="Corporate Icon Pack Deck",
        sections=[
            {
                "heading": "Strategic Pillars",
                "icon_items": [
                    {"icon": "supply_chain", "heading": "Global Logistics", "text": "End-to-end delivery."},
                    {"icon": "pack:cyber_shield", "heading": "Zero Trust", "text": "Hardened perimeter."},
                    {"icon": "sustainability", "heading": "Net Zero", "text": "ESG commitments."},
                    {"icon": "rocket", "heading": "Innovation", "text": "Built-in fallback icon."},
                ],
            },
            {
                "heading": "Operational KPIs",
                "metrics": [
                    {"label": "On-Time", "value": "99.4%", "icon": "logistics"},
                    {"label": "Uptime", "value": "99.99%", "icon": "Cyber Shield"},
                ],
                "callout": {
                    "title": "Security",
                    "text": "All controls verified.",
                    "icon": "pack:cyber_shield",
                },
            },
        ],
        provenance=prov,
        template_bytes=pack_bytes,
    )
    verify_office_output_invariants(out, original_bytes=pack_bytes, fmt="pptx", expected_provenance=prov)
    assert set(meta.get("pack_icons_used") or []) == {
        "supply_chain",
        "cyber_shield",
        "esg_sustainability_leaf",
    }
    out_parts = _unzip(out)
    assert meta["slide_count"] == 3
    assert 'Extension="svg" ContentType="image/svg+xml"' in out_parts["[Content_Types].xml"].decode()
    svg_files = [k for k in out_parts if k.startswith("ppt/media/") and k.endswith(".svg")]
    assert len(svg_files) == 1
    from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts

    out_slides = [sp for _, _, sp in _pptx_ordered_slide_parts(out_parts)]
    s2_xml = out_parts[out_slides[1]].decode()
    assert "hlinkClick" not in s2_xml
    assert "Global supply chain and logistics delivery truck" in s2_xml
    assert "svgBlip" in s2_xml

    mut, mut_meta = mutate_pptx(
        out,
        [
            {
                "op": "add_icon",
                "slide_index": 1,
                "icon": "pack:cyber_shield",
                "x_in": 10.5,
                "y_in": 1.2,
                "size_in": 0.6,
            },
            {
                "op": "add_slide",
                "heading": "Supply Chain Deep Dive",
                "metrics": [{"label": "Fulfillment", "value": "98%", "icon": "supply_chain"}],
            },
        ],
        provenance=prov,
        pack_template_bytes=pack_bytes,
    )
    verify_office_output_invariants(mut, original_bytes=out, fmt="pptx", expected_provenance=prov)
    assert mut_meta["operations_applied"][0]["icon"] == "cyber_shield"
    assert mut_meta["operations_applied"][0]["icon_source"] == "slide_pack"
    mut_parts = _unzip(mut)
    mut_slides = [sp for _, _, sp in _pptx_ordered_slide_parts(mut_parts)]
    assert "Global supply chain and logistics delivery truck" in mut_parts[mut_slides[3]].decode()


def test_icon_safety_and_invariants():
    """M5 (duplicate shape IDs, custDataLst/imgLayer/AlternateContent scrubbing & invariant checks),
    M6 (EMF picture rejected at harvest time + warning on missed pack: icon), and
    M7 (mutate_pptx add_icon('target') on ordinary deck does not hijack 'Target Market')."""
    from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts
    from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template

    prov = _prov()
    base_bytes = _build_corporate_template(is_potx=False)
    parts = _unzip(base_bytes)

    parts["ppt/media/legacy.emf"] = b"\x01\x00\x00\x00" + b"\x00" * 64
    s1_rels = parts["ppt/slides/_rels/slide1.xml.rels"].decode()
    s1_rels = s1_rels.replace(
        "</Relationships>",
        '<Relationship Id="rId80" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/legacy.emf"/>'
        "</Relationships>",
    )
    parts["ppt/slides/_rels/slide1.xml.rels"] = s1_rels.encode()

    dup_alpha = (
        '<p:sp><p:nvSpPr><p:cNvPr id="777" name="Alpha Star" descr="Alpha star icon"/><p:cNvSpPr/><p:nvPr>'
        '<p:custDataLst><p:tags r:id="rId99"/></p:custDataLst>'
        "</p:nvPr></p:nvSpPr>"
        '<p:spPr><a:xfrm><a:off x="600000" y="2000000"/><a:ext cx="450000" cy="450000"/></a:xfrm>'
        '<a:prstGeom prst="star5"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="112233"/></a:solidFill>'
        '<a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}">'
        '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rId98"/></a14:imgProps>'
        "</a:ext></a:extLst>"
        "</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"
    )
    dup_beta = (
        '<p:sp><p:nvSpPr><p:cNvPr id="777" name="Beta Diamond" descr="Beta diamond icon"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="1300000" y="2000000"/><a:ext cx="450000" cy="450000"/></a:xfrm>'
        '<a:prstGeom prst="diamond"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="445566"/></a:solidFill>'
        "</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"
    )
    bad_mc = (
        '<p:sp><p:nvSpPr><p:cNvPr id="778" name="Bad Alternate" descr="Should be skipped"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="2000000" y="2000000"/><a:ext cx="450000" cy="450000"/></a:xfrm>'
        '<a:prstGeom prst="heart"><a:avLst/></a:prstGeom>'
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        '<mc:Choice Requires="a14"><a:solidFill><a:srgbClr val="990000"/></a:solidFill></mc:Choice>'
        "<mc:Fallback><a:noFill/></mc:Fallback></mc:AlternateContent>"
        "</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"
    )
    bad_emf = (
        '<p:pic><p:nvPicPr><p:cNvPr id="779" name="Legacy EMF" descr="Unsupported EMF graphic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="rId80"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr><a:xfrm><a:off x="2700000" y="2000000"/><a:ext cx="450000" cy="450000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )
    s1_xml = (
        parts["ppt/slides/slide1.xml"]
        .decode()
        .replace("</p:spTree>", dup_alpha + dup_beta + bad_mc + bad_emf + "</p:spTree>")
    )
    parts["ppt/slides/slide1.xml"] = s1_xml.encode()
    pack_bytes = _rezip(parts)

    cat = inspect_pptx_template(parts)
    by_id = {ic.icon_id: ic for ic in cat.icons}
    assert "alpha_star" in by_id
    assert "beta_diamond" in by_id
    assert "bad_alternate" not in by_id
    assert "legacy_emf" not in by_id

    out, meta = create_pptx(
        title="Audit Icon Verification",
        sections=[
            {
                "heading": "Icon Clone Check",
                "icon_items": [
                    {"icon": "pack:beta_diamond", "heading": "Beta", "text": "Should clone diamond."},
                    {
                        "icon": "pack:alpha_star",
                        "heading": "Alpha",
                        "text": "Should scrub extra metadata cleanly.",
                    },
                    {"icon": "pack:nonexistent_bank", "heading": "Fallback", "text": "Should warn on miss."},
                ],
            }
        ],
        provenance=prov,
        template_bytes=pack_bytes,
    )
    verify_office_output_invariants(out, original_bytes=pack_bytes, fmt="pptx", expected_provenance=prov)
    out_parts = _unzip(out)
    out_slides = [sp for _, _, sp in _pptx_ordered_slide_parts(out_parts)]
    s2_xml = out_parts[out_slides[1]].decode()
    assert 'prst="diamond"' in s2_xml and "Beta diamond icon" in s2_xml
    assert 'prst="star5"' in s2_xml and "Alpha star icon" in s2_xml
    assert "custDataLst" not in s2_xml
    assert "imgLayer" not in s2_xml
    assert "imgProps" not in s2_xml
    assert any("nonexistent_bank" in w for w in (meta.get("warnings") or []))

    bad_parts = _unzip(out)
    bad_parts[out_slides[1]] = s2_xml.replace(
        "</p:spTree>",
        '<p:sp><p:nvSpPr><p:cNvPr id="999" name="Bad"/><p:cNvSpPr><a:spLocks/></p:cNvSpPr><p:nvPr>'
        "<p:custDataLst/></p:nvPr></p:nvSpPr><p:spPr/></p:sp></p:spTree>",
    ).encode()
    with pytest.raises(ValueError, match="custDataLst"):
        verify_office_output_invariants(_rezip(bad_parts), fmt="pptx")

    ordinary, _ = create_pptx(
        title="Ordinary Deck",
        sections=[{"heading": "Market", "bullets": ["Focus on enterprise."]}],
        provenance=prov,
    )
    ord_parts = _unzip(ordinary)
    ord_slides = [sp for _, _, sp in _pptx_ordered_slide_parts(ord_parts)]
    target_shape = (
        '<p:sp><p:nvSpPr><p:cNvPr id="888" name="Target Market" descr="Target Market"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="600000" y="2000000"/><a:ext cx="500000" cy="500000"/></a:xfrm>'
        '<a:prstGeom prst="pentagon"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
    )
    ord_parts[ord_slides[1]] = (
        ord_parts[ord_slides[1]].decode().replace("</p:spTree>", target_shape + "</p:spTree>").encode()
    )
    ordinary2 = _rezip(ord_parts)

    mut_ord, mut_meta = mutate_pptx(
        ordinary2,
        [{"op": "add_icon", "slide_index": 1, "icon": "target", "x_in": 9.5, "y_in": 1.4}],
        provenance=prov,
    )
    verify_office_output_invariants(mut_ord, original_bytes=ordinary2, fmt="pptx", expected_provenance=prov)
    assert mut_meta["operations_applied"][0]["icon"] == "target"
    assert mut_meta["operations_applied"][0].get("icon_source") != "slide_pack"
