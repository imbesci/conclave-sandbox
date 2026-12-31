from __future__ import annotations

from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

from tests.office.corporate_decks.helpers import _build_corporate_template, _prov, _rezip, _unzip


def _build_canva_widescreen_template() -> bytes:
    """Build a synthetic 20" x 11.25" Canva/Google Slides export matching real-world failure patterns:
    - Office 2007 default theme (`4F81BD`, Arial)
    - Warm tan master background (`DFC7AB`) + static bottom-right master brand box (`CANVA CORPORATION`)
    - BLANK layout with stale unscaled Google Slides `ftr`/`sldNum` at `y = 6.95 in` (62% height)
    - Unused `CUSTOM_9` side-banner layout (narrow 6.78" title beside 1.53"-tall header body)
    - Sample slides all using BLANK, with `2B1C09` espresso text, `7B5325` bronze accent, `FFFDFC` white cards,
      Roboto font, and oversized 96pt/155pt display cover headlines on slide 0!
    """
    import re

    parts = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    parts["ppt/presentation.xml"] = parts["ppt/presentation.xml"].replace(
        b'cx="12192000" cy="6858000"', b'cx="18288000" cy="10287000"'
    )
    parts["ppt/theme/theme1.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">'
        b"<a:themeElements>"
        b'<a:clrScheme name="Office">'
        b'<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        b'<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
        b'<a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>'
        b'<a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4>'
        b'<a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6>'
        b'<a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink>'
        b"</a:clrScheme>"
        b'<a:fontScheme name="Office">'
        b'<a:majorFont><a:latin typeface="Arial"/></a:majorFont>'
        b'<a:minorFont><a:latin typeface="Arial"/></a:minorFont>'
        b'</a:fontScheme><a:fmtScheme name="Office"/></a:themeElements></a:theme>'
    )
    parts["ppt/slideMasters/slideMaster1.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        b'<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="DFC7AB"/></a:solidFill></p:bgPr></p:bg><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="11" name="MasterBrand"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="15050000" y="9470000"/><a:ext cx="2212000" cy="246000"/></a:xfrm></p:spPr>'
        b'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>'
        b'<a:p><a:r><a:rPr lang="en-US" sz="1200" b="1"><a:solidFill><a:srgbClr val="2B1C09"/></a:solidFill>'
        b'<a:latin typeface="Roboto"/></a:rPr><a:t>CANVA CORPORATION</a:t></a:r></a:p></p:txBody></p:sp>'
        b"</p:spTree></p:cSld>"
        b'<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        b'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        b'<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/>'
        b'<p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst>'
        b"</p:sldMaster>"
    )
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>'
        b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        b"</Relationships>"
    )
    for k in list(parts.keys()):
        if re.fullmatch(r"ppt/slideLayouts/(?:_rels/)?slideLayout[3-9]\.xml(?:\.rels)?", k):
            parts.pop(k, None)
    parts["ppt/slideLayouts/slideLayout1.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">'
        b'<p:cSld name="BLANK"><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Ftr"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" idx="11"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="3127000" y="6355000"/><a:ext cx="2898000" cy="365000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Num"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="12"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="6556000" y="6355000"/><a:ext cx="2130000" cy="365000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b"</p:spTree></p:cSld></p:sldLayout>"
    )
    parts["ppt/slideLayouts/slideLayout2.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        b'<p:cSld name="CUSTOM_9"><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="877000" y="713000"/><a:ext cx="6199000" cy="1399000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="3" name="SideHdr"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="7690000" y="713000"/><a:ext cx="9116000" cy="1399000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        b"</p:spTree></p:cSld></p:sldLayout>"
    )
    parts["ppt/slides/slide1.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        b'<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="DFC7AB"/></a:solidFill></p:bgPr></p:bg><p:spTree>'
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="10" name="RightPanel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="12100000" y="0"/><a:ext cx="6188000" cy="10287000"/></a:xfrm>'
        b'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="7B5325"/></a:solidFill></p:spPr></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="11" name="CardSample"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="1200000" cy="400000"/></a:xfrm>'
        b'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFDFC"/></a:solidFill></p:spPr></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="185" name="CoverLine1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="1024000" y="5522000"/><a:ext cx="10762000" cy="1481000"/></a:xfrm></p:spPr>'
        b'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>'
        b'<a:p><a:r><a:rPr lang="en-US" sz="9600" b="1"><a:solidFill><a:srgbClr val="2B1C09"/></a:solidFill>'
        b'<a:latin typeface="Roboto"/></a:rPr><a:t>STOCKS TRADING</a:t></a:r></a:p></p:txBody></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="186" name="CoverLine2"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="1024000" y="6876000"/><a:ext cx="16230000" cy="2395000"/></a:xfrm></p:spPr>'
        b'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>'
        b'<a:p><a:r><a:rPr lang="en-US" sz="15581" b="1"><a:solidFill><a:srgbClr val="2B1C09"/></a:solidFill>'
        b'<a:latin typeface="Roboto"/></a:rPr><a:t>BUSINESS PLAN</a:t></a:r></a:p></p:txBody></p:sp>'
        b"</p:spTree></p:cSld></p:sld>"
    )
    parts["ppt/slides/_rels/slide1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        b"</Relationships>"
    )
    return _rezip(parts)


def test_canva_widescreen_scaling_palette_autofit_wide_table_and_master_replace():
    """Verify every root cause from live widescreen Canva/Google Slides migrations is solved:
    1. Office 2007 default theme + BLANK sample slides -> `slide_shapes` mode; `CUSTOM_9` banner -> `custom` (not `content`).
    2. 20"x11.25" canvas applies 1.5x universal scaling, harmonious high-contrast palette (no white-on-white or cool-slate),
       and clean BLANK editorial layouts.
    3. Cloned display headlines auto-fit font size down cleanly with zero overlap or clipping.
    4. Wide (>=6 col) table + bullets automatically stacks full-width above a 2-column horizontal strip.
    5. `replace_text(..., include_masters=True)` updates and auto-fits static master brand text.
    6. Negative chart currency formats as `-$30M` (not `$-30M`).
    """
    from sandbox_mcp.office.pptx.text_edits import _pptx_ordered_slide_parts
    from sandbox_mcp.pptx_builder.number_format import _fmt_val
    from sandbox_mcp.pptx_templates.colors import contrast_ratio
    from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template

    assert _fmt_val(-30, "$", "M") == "-$30M"
    assert _fmt_val(48, "$", "M") == "$48M"

    tpl = _build_canva_widescreen_template()
    cat = inspect_pptx_template(_unzip(tpl))
    assert cat.styling_mode == "slide_shapes"
    assert cat.detected_surface_hex == "FFFDFC"
    assert cat.detected_text_hex == "2B1C09"
    by_name = {l.name: l for l in cat.layouts}
    assert by_name["CUSTOM_9"].role == "custom"
    assert by_name["BLANK"].master_footer_boxes

    resolved = resolve_theme("institutional", template_catalog=cat)
    assert resolved.bg == "DFC7AB"
    assert resolved.surface == "FFFDFC"
    for hx in resolved.chart_palette:
        assert contrast_ratio(hx, resolved.surface) >= 2.0
        assert contrast_ratio(hx, resolved.bg) >= 2.0
    assert contrast_ratio(resolved.footer, resolved.bg) >= 3.2

    prov = _prov()
    out, meta = create_pptx(
        title="Q1 2027 Cross-Desk Strategy",
        sections=[
            {
                "clone_slide": 0,
                "replacements": {
                    "STOCKS TRADING": "Q1 2027 CROSS-DESK",
                    "BUSINESS PLAN": "INVESTMENT STRATEGY",
                },
            },
            {
                "kicker": "AGENDA",
                "heading": "Q1 2027 Cross-Desk Investment Strategy",
                "subtitle": "Rates Curve Steepening & Core Conviction",
                "steps": [
                    {"number": "01", "heading": "Macro", "text": "Curve steepening"},
                    {"number": "02", "heading": "Credit", "text": "Deleveraging"},
                    {"number": "03", "heading": "Utilities", "text": "AI load growth"},
                    {"number": "04", "heading": "Healthcare", "text": "Phase III"},
                    {"number": "05", "heading": "Risk", "text": "Limit governance"},
                ],
            },
            {
                "kicker": "RISK",
                "heading": "Desk Risk Limits & Action Items",
                "table": {
                    "columns": ["Issuer", "Rating", "Limit", "Current", "Util %", "Headroom", "Stance"],
                    "rows": [
                        ["Northwind", "BB", "$150M", "$112M", "74.7%", "$38M", "Add > +250 bps"],
                        ["Harbor", "A-", "$250M", "$205M", "82.0%", "$45M", "Core Overweight"],
                        ["Total", "Comp.", "$400M", "$317M", "79.3%", "$83M", "Within limits"],
                    ],
                    "total_row": True,
                },
                "bullets": [
                    "**Northwind:** Add on spread widening.",
                    "**Harbor:** Participate in Q1 green bond.",
                    "**Kestrel:** Cap credit below 60%.",
                    "**Rates:** Rotate into 3Y IG carry.",
                ],
            },
        ],
        provenance=prov,
        template_bytes=tpl,
        brand={"footer_text": "Conclave Institutional Markets"},
    )
    verify_office_output_invariants(out, original_bytes=tpl, fmt="pptx", expected_provenance=prov)
    assert meta["layouts_used"] == ["clone:0", "BLANK", "BLANK"]
    assert meta["qa"]["passed"] is True
    assert meta["qa"]["high_count"] == 0
    assert meta["qa"]["score"] >= 95

    parts = _unzip(out)
    ordered = [sp for _, _, sp in _pptx_ordered_slide_parts(parts)]
    s1 = parts[ordered[0]].decode()
    assert "normAutofit" in s1
    assert 'sz="15581"' not in s1
    s2 = parts[ordered[1]].decode()
    assert 'name="HeaderAccentPill"' in s2
    assert 'type="ftr"' not in s2
    s3 = parts[ordered[2]].decode()
    assert 'name="TblSideTextL"' in s3 and 'name="TblSideTextR"' in s3

    mut, mut_meta = mutate_pptx(
        out,
        [
            {
                "op": "replace_text",
                "find": "CANVA CORPORATION",
                "replace": "CONCLAVE INSTITUTIONAL MARKETS",
                "include_masters": True,
            }
        ],
        provenance=prov,
    )
    verify_office_output_invariants(mut, original_bytes=out, fmt="pptx", expected_provenance=prov)
    m_xml = _unzip(mut)["ppt/slideMasters/slideMaster1.xml"].decode()
    assert "CONCLAVE INSTITUTIONAL MARKETS" in m_xml and "CANVA CORPORATION" not in m_xml
    assert "normAutofit" in m_xml
    assert mut_meta["qa"]["passed"] is True
