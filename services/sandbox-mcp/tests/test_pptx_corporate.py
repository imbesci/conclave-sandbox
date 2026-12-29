"""Comprehensive tests for corporate PowerPoint theming, Brand Kits, .pptx/.potx templates,
offline vector icons, logos, images, slide cloning, and security invariants."""

from __future__ import annotations

import base64
import io
import zipfile

import pytest
from lxml import etree as LET
from PIL import Image
from sandbox_mcp.office import (
    DeliverableProvenance,
    create_pptx,
    inspect_pptx,
    mutate_pptx,
    verify_office_output_invariants,
)
from sandbox_mcp.office_worker import _runtime_bundle_b64, run_office_worker
from sandbox_mcp.pptx_builder import THEMES, resolve_theme
from sandbox_mcp.pptx_icons import ICON_CATALOG, list_icons, render_icon_shapes, resolve_icon_name
from sandbox_mcp.pptx_templates import (
    _parse_jpeg_dims_pure,
    _parse_png_dims_pure,
    contrast_ratio,
    validate_and_measure_image,
)

_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"


def _prov() -> DeliverableProvenance:
    return DeliverableProvenance(
        space_id="sp_corp",
        epoch=5,
        task_id="task_corp_1",
        root_task_id="task_corp_root",
        sources=["store1:q4-metrics", "docs:brand-guide"],
    )


def _make_png(w: int = 120, h: int = 40, color: tuple[int, int, int] = (15, 23, 42)) -> bytes:
    buf = io.BytesIO()
    img = Image.new("RGB", (w, h), color)
    img.save(buf, format="PNG")
    return buf.getvalue()


def _make_jpeg(w: int = 160, h: int = 100, color: tuple[int, int, int] = (180, 30, 50)) -> bytes:
    buf = io.BytesIO()
    img = Image.new("RGB", (w, h), color)
    img.save(buf, format="JPEG", quality=85)
    return buf.getvalue()


def _build_corporate_template(
    *,
    is_potx: bool = False,
    zero_slides: bool = False,
    slide_w: int = 12_192_000,
    slide_h: int = 6_858_000,
    include_mip: bool = False,
    include_macros: bool = False,
) -> bytes:
    """Build a realistic corporate PowerPoint template (.pptx or .potx) with custom theme,
    Slide Master with corporate logo & placeholder bounds, 6 named Slide Layouts, and optional
    sample slides + sample-only media + MIP labels + malicious parts."""
    master_logo = _make_png(140, 44, (0, 58, 112))
    sample_photo = _make_jpeg(240, 140, (200, 16, 46))

    theme_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AcmeCorp">
  <a:themeElements>
    <a:clrScheme name="AcmeCorp">
      <a:dk1><a:sysClr val="windowText" lastClr="102030"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="003A70"/></a:dk2>
      <a:lt2><a:srgbClr val="F2F5F9"/></a:lt2>
      <a:accent1><a:srgbClr val="C8102E"/></a:accent1>
      <a:accent2><a:srgbClr val="003A70"/></a:accent2>
      <a:accent3><a:srgbClr val="00857C"/></a:accent3>
      <a:accent4><a:srgbClr val="D97706"/></a:accent4>
      <a:accent5><a:srgbClr val="4B5563"/></a:accent5>
      <a:accent6><a:srgbClr val="0284C7"/></a:accent6>
      <a:hlink><a:srgbClr val="003A70"/></a:hlink>
      <a:folHlink><a:srgbClr val="C8102E"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="AcmeFonts">
      <a:majorFont><a:latin typeface="Georgia"/><a:ea typeface=""/><a:cs typeface="Georgia"/></a:majorFont>
      <a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface="Arial"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="AcmeFmt">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"""

    master_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="2" name="CorpMasterLogo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId8"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="{slide_w - 1_600_000}" y="220000"/><a:ext cx="1200000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="MasterTitle"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="600000" y="260000"/><a:ext cx="{slide_w - 2_400_000}" cy="700000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="MasterBody"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="600000" y="1200000"/><a:ext cx="{slide_w - 1_200_000}" cy="{slide_h - 1_850_000}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"
            accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
    <p:sldLayoutId id="2147483650" r:id="rId2"/>
    <p:sldLayoutId id="2147483651" r:id="rId3"/>
    <p:sldLayoutId id="2147483652" r:id="rId4"/>
    <p:sldLayoutId id="2147483653" r:id="rId5"/>
    <p:sldLayoutId id="2147483654" r:id="rId6"/>
  </p:sldLayoutIdLst>
</p:sldMaster>"""

    master_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout5.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout6.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/corp_master_logo.png"/>
</Relationships>"""

    def _layout_xml(name: str, ltype: str, ph_shapes: str, bg: str = "") -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            f'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="{ltype}">'
            f'<p:cSld name="{name}">{bg}<p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f"{ph_shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"
        )

    def _ph_sp(sid: int, name: str, ph_attrs: str, x: int = 0, y: int = 0, cx: int = 0, cy: int = 0) -> str:
        sppr = (
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm></p:spPr>'
            if cx > 0 and cy > 0
            else "<p:spPr/>"
        )
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr><p:ph {ph_attrs}/></p:nvPr></p:nvSpPr>'
            f"{sppr}<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"
        )

    half_w = (slide_w - 1_400_000) // 2
    layouts = [
        _layout_xml(
            "Title Slide",
            "title",
            _ph_sp(2, "Title 1", 'type="ctrTitle"', 600_000, 1_500_000, slide_w - 1_200_000, 1_400_000)
            + _ph_sp(3, "Subtitle 2", 'type="subTitle" idx="1"', 600_000, 3_100_000, slide_w - 1_200_000, 1_000_000)
            + _ph_sp(4, "Date 3", 'type="dt" idx="10"', 600_000, slide_h - 700_000, 3_000_000, 350_000),
            bg='<p:bg><p:bgPr><a:solidFill><a:srgbClr val="003A70"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>',
        ),
        _layout_xml(
            "Section Header",
            "secHead",
            _ph_sp(2, "Title 1", 'type="title"', 600_000, 2_100_000, slide_w - 1_200_000, 1_100_000)
            + _ph_sp(3, "Text 2", 'type="body" idx="1"', 600_000, 3_400_000, slide_w - 1_200_000, 900_000),
        ),
        _layout_xml(
            "Title and Content",
            "obj",
            # Title & Body intentionally omit xfrm so inheritance from Slide Master is tested!
            _ph_sp(2, "Title 1", 'type="title"')
            + _ph_sp(3, "Content Placeholder 2", 'idx="1"')
            + _ph_sp(4, "Footer 3", 'type="ftr" idx="11"', 600_000, slide_h - 450_000, 5_000_000, 300_000)
            + _ph_sp(5, "Slide Number 4", 'type="sldNum" idx="12"', slide_w - 1_600_000, slide_h - 450_000, 1_000_000, 300_000),
        ),
        _layout_xml(
            "Two Content",
            "twoObj",
            _ph_sp(2, "Title 1", 'type="title"', 600_000, 260_000, slide_w - 2_400_000, 700_000)
            + _ph_sp(3, "Left Content", 'idx="1"', 600_000, 1_200_000, half_w, slide_h - 1_850_000)
            + _ph_sp(4, "Right Content", 'idx="2"', 600_000 + half_w + 200_000, 1_200_000, half_w, slide_h - 1_850_000),
        ),
        _layout_xml(
            "Title Only",
            "titleOnly",
            _ph_sp(2, "Title 1", 'type="title"', 600_000, 260_000, slide_w - 2_400_000, 700_000)
            + _ph_sp(3, "Footer 2", 'type="ftr" idx="11"', 600_000, slide_h - 450_000, 5_000_000, 300_000)
            + _ph_sp(4, "Slide Number 3", 'type="sldNum" idx="12"', slide_w - 1_600_000, slide_h - 450_000, 1_000_000, 300_000),
        ),
        _layout_xml("Blank", "blank", ""),
    ]
    layout_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""

    parts: dict[str, bytes] = {
        "_rels/.rels": (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            b"</Relationships>"
        ),
        "ppt/theme/theme1.xml": theme_xml.encode(),
        "ppt/slideMasters/slideMaster1.xml": master_xml.encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": master_rels.encode(),
        "ppt/media/corp_master_logo.png": master_logo,
    }
    overrides = [
        f'<Override PartName="/ppt/presentation.xml" ContentType="{"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml" if is_potx else "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"}"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for i, lxml in enumerate(layouts, start=1):
        parts[f"ppt/slideLayouts/slideLayout{i}.xml"] = lxml.encode()
        parts[f"ppt/slideLayouts/_rels/slideLayout{i}.xml.rels"] = layout_rels.encode()
        overrides.append(
            f'<Override PartName="/ppt/slideLayouts/slideLayout{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        )

    sld_ids_xml = ""
    pres_rels_extra = ""
    if not zero_slides:
        # Sample Slide 1: Cover showcase with sample-only JPEG photo and custom placeholder text
        s1_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="CoverHeadline"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{{DECK_TITLE}}</a:t></a:r></a:p></p:txBody></p:sp>
    <p:pic>
      <p:nvPicPr><p:cNvPr id="3" name="HeroPhoto"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
      <p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr><a:xfrm><a:off x="8000000" y="1500000"/><a:ext cx="3200000" cy="2200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
    </p:pic>
  </p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"""
        parts["ppt/slides/slide1.xml"] = s1_xml.encode()
        parts["ppt/slides/_rels/slide1.xml.rels"] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/sample_only.jpg"/>'
            b"</Relationships>"
        )
        parts["ppt/media/sample_only.jpg"] = sample_photo
        overrides.append('<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
        sld_ids_xml = '<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>'
        pres_rels_extra = '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'

    parts["ppt/presentation.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'{sld_ids_xml}<p:sldSz cx="{slide_w}" cy="{slide_h}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>'
    ).encode()
    parts["ppt/_rels/presentation.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
        f"{pres_rels_extra}</Relationships>"
    ).encode()

    if include_mip:
        parts["docMetadata/LabelInfo.xml"] = b'<clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata"/>'
        parts["docProps/custom.xml"] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            b'<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="MSIP_Label_corp_Enabled">'
            b"<vt:lpwstr>true</vt:lpwstr></property></Properties>"
        )
        overrides.append('<Override PartName="/docMetadata/LabelInfo.xml" ContentType="application/xml"/>')
        overrides.append('<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>')

    if include_macros:
        parts["ppt/vbaProject.bin"] = b"FAKEVBA"
        parts["ppt/embeddings/evil.bin"] = b"FAKEOLE"

    parts["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        + "".join(overrides)
        + "</Types>"
    ).encode()

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for k in sorted(parts):
            zf.writestr(k, parts[k])
    return buf.getvalue()


def test_offline_vector_icon_library_and_aliases():
    assert len(ICON_CATALOG) >= 75
    grouped = list_icons()
    assert {"finance", "strategy", "people", "governance", "tech", "ops", "esg", "arrows"}.issubset(grouped.keys())
    assert resolve_icon_name("revenue") == "dollar"
    assert resolve_icon_name("growth") == "trending_up"
    assert resolve_icon_name("compliance") == "shield_check"
    assert resolve_icon_name("risk") == "alert_triangle"
    assert resolve_icon_name("revenue_growth") == "dollar"
    assert resolve_icon_name("totally_nonexistent_xyzzy") is None

    class _Seq:
        def __init__(self) -> None:
            self.n = 2

        def next(self) -> int:
            v = self.n
            self.n += 1
            return v

    wrap = (
        '<root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    )
    for icon_name in ICON_CATALOG:
        shapes = render_icon_shapes(_Seq(), icon_name, 100_000, 100_000, 420_000, color="scheme:accent1", badge_fill="EFF6FF")
        assert shapes
        root = LET.fromstring((wrap + "".join(shapes) + "</root>").encode())
        # Verify schemeClr is emitted for vector strokes/fills
        assert root.findall(f".//{{{_NS_A}}}schemeClr[@val='accent1']")


def test_custom_brand_kit_wcag_contrast_presets_and_dynamic_theme_xml():
    prov = _prov()
    # 1. All 7 built-in presets produce deterministic valid decks with matching theme1.xml
    for preset in THEMES:
        data, meta = create_pptx(
            title=f"Deck {preset}",
            sections=[{"heading": "Summary", "bullets": ["Item 1", "Item 2"]}],
            provenance=prov,
            theme=preset,
        )
        assert meta["theme_applied"] == preset
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            txml = zf.read("ppt/theme/theme1.xml").decode()
            assert THEMES[preset].accent in txml

    # 2. Custom shorthand Brand Kit + low-contrast hardening check
    bad_brand = resolve_theme({"bg": "#0A0A0A", "text": "#121212", "title": "#141414", "primary": "#003A70", "accent": "#C8102E"})
    assert contrast_ratio(bad_brand.text, bad_brand.bg) >= 4.5
    assert contrast_ratio(bad_brand.title, bad_brand.bg) >= 4.5
    assert contrast_ratio(bad_brand.table_hdr_fg, bad_brand.table_hdr_bg) >= 4.5

    # 3. Full executive deck with custom Brand Kit, logos, icons, icon_grid, process steps, chart & image
    logo_light = _make_png(160, 48, (0, 58, 112))
    logo_dark = _make_png(160, 48, (255, 255, 255))
    slide_photo = _make_jpeg(320, 200, (12, 120, 100))

    sections = [
        {"heading": "Part 1: Executive Overview", "layout": "section", "subtitle": "Q4 Corporate Performance"},
        {
            "heading": "Key Performance Indicators",
            "kicker": "FINANCIALS",
            "metrics": [
                {"label": "Revenue", "value": "$412M", "delta": "+18% YoY", "icon": "revenue"},
                {"label": "EBITDA Margin", "value": "28.4%", "delta": "+210 bps", "icon": "margin"},
                {"label": "Risk Score", "value": "Low", "tone": "positive", "icon": "compliance"},
            ],
            "chart": {
                "type": "bar",
                "title": "Quarterly Revenue ($M)",
                "labels": ["Q1", "Q2", "Q3", "Q4"],
                "series": [{"name": "FY26", "values": [88, 96, 108, 120]}],
                "value_prefix": "$",
                "value_suffix": "M",
            },
            "bullets": ["**Expansion:** Enterprise ARR grew 24% across EMEA and North America."],
            "callout": {"title": "Board Takeaway", "text": "Ahead of plan on both revenue and margin.", "tone": "positive"},
        },
        {
            "heading": "Core Strategic Pillars",
            "layout": "icon_grid",
            "icon_items": [
                {"icon": "globe", "heading": "Global Expansion", "text": "Launch DACH & Nordics offices."},
                {"icon": "cpu", "heading": "AI Automation", "text": "Cut underwriting cycle time 40%."},
                {"icon": "shield_check", "heading": "Enterprise Trust", "text": "SOC2 Type II + ISO 27001."},
                {"icon": "leaf", "heading": "ESG Alignment", "text": "Net-zero cloud footprint by 2028."},
            ],
        },
        {
            "heading": "Execution Roadmap",
            "layout": "process",
            "steps": [
                {"date": "Q1 2027", "icon": "search", "heading": "Discovery", "text": "Audit legacy systems."},
                {"date": "Q2 2027", "icon": "wrench", "heading": "Build", "text": "Ship corporate brand engine."},
                {"date": "Q3 2027", "icon": "rocket", "heading": "Rollout", "text": "Deploy across all divisions."},
            ],
        },
        {
            "heading": "Product Preview",
            "image": {"caption": "Live portfolio dashboard", "position": "right", "fit": "cover"},
            "bullets": ["**Real-time telemetry:** Sub-second updates.", "**Zero drift:** Unified schema."],
        },
    ]
    brand = {
        "brand_name": "Acme Capital Partners",
        "primary": "#003A70",
        "accent": "#C8102E",
        "heading_font": "Georgia",
        "body_font": "Arial",
        "footer_text": "CONFIDENTIAL — ACME CAPITAL PARTNERS",
        "logo_position": "top_right",
        "logo_width_in": 1.4,
    }
    b1, m1 = create_pptx(
        title="FY26 Board Review",
        subtitle="Annual Strategy & Capital Allocation",
        sections=sections,
        provenance=prov,
        brand=brand,
        logo_bytes=logo_light,
        logo_dark_bytes=logo_dark,
        slide_images={4: slide_photo},
    )
    b2, _ = create_pptx(
        title="FY26 Board Review",
        subtitle="Annual Strategy & Capital Allocation",
        sections=sections,
        provenance=prov,
        brand=brand,
        logo_bytes=logo_light,
        logo_dark_bytes=logo_dark,
        slide_images={4: slide_photo},
    )
    assert b1 == b2, "Branded PPTX with logos, charts, icons, and images must be byte-deterministic"
    assert m1["slide_count"] == 6
    verify_office_output_invariants(b1, fmt="pptx", expected_provenance=prov)

    with zipfile.ZipFile(io.BytesIO(b1)) as zf:
        names = set(zf.namelist())
        # Logos deduplicated once per variant in ppt/media/
        logo_files = [n for n in names if n.startswith("ppt/media/brand_logo")]
        assert len(logo_files) == 2
        txml = zf.read("ppt/theme/theme1.xml").decode()
        assert 'typeface="Georgia"' in txml and 'typeface="Arial"' in txml
        assert "C8102E" in txml
        # Verify custom footer and cover-cropped image srcRect exist
        s3 = zf.read("ppt/slides/slide3.xml").decode()
        assert "CONFIDENTIAL — ACME CAPITAL PARTNERS" in s3
        assert "<a:custGeom>" in s3
        s6 = zf.read("ppt/slides/slide6.xml").decode()
        assert "<a:srcRect " in s6


@pytest.mark.parametrize(("is_potx", "zero_slides"), [(False, False), (True, False), (True, True)])
def test_corporate_powerpoint_template_inheritance_potx_and_mip(is_potx: bool, zero_slides: bool):
    prov = _prov()
    tpl = _build_corporate_template(
        is_potx=is_potx,
        zero_slides=zero_slides,
        slide_w=9_144_000,  # 4:3 corporate template geometry test!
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
    assert tinfo["theme"]["colors"]["dk1"] == "102030"  # resolved from sysClr lastClr!
    assert tinfo["theme"]["major_font"] == "Georgia"
    assert tinfo["theme"]["minor_font"] == "Arial"
    assert tinfo["layout_count"] == 6
    roles = {l["name"]: l["role"] for l in tinfo["layouts"]}
    assert roles["Title Slide"] == "cover"
    assert roles["Section Header"] == "section"
    assert roles["Title and Content"] == "content"
    assert roles["Two Content"] == "two_column"
    assert roles["Title Only"] == "title_only"
    # Default inspect emits compact layout summaries (N2); template_only=True emits full placeholder bounds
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
            "table": {"columns": ["Region", "FY26 ($M)"], "rows": [["NA", "72.0"], ["EMEA", "48.0"]], "total_row": True},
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
    assert meta1["slide_count"] == 6  # Cover + 4 sections + Provenance
    assert meta1["layouts_used"][:5] == [
        "Title Slide",
        "Section Header",
        "Title and Content",
        "Two Content",
        "Title Only",
    ]
    # MIP labels survived & malicious VBA/OLE were stripped!
    verify_office_output_invariants(out1, original_bytes=tpl, fmt="pptx", expected_provenance=prov)

    with zipfile.ZipFile(io.BytesIO(out1)) as zf:
        names = set(zf.namelist())
        assert "ppt/vbaProject.bin" not in names
        assert "ppt/embeddings/evil.bin" not in names
        assert "ppt/media/corp_master_logo.png" in names, "Master corporate logo must survive sample-slide cleanup!"
        assert "ppt/media/sample_only.jpg" not in names, "Unreferenced sample-slide-only photo must be pruned!"
        assert "docMetadata/LabelInfo.xml" in names
        # Output ContentType MUST be standard .pptx even when input was .potx!
        ct = zf.read("[Content_Types].xml").decode()
        assert "presentationml.presentation.main+xml" in ct
        assert "presentationml.template.main+xml" not in ct
        # Slide size preserved at 4:3 (9144000 x 6858000)
        pres = LET.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres.find(f"{{{_NS_P}}}sldSz")
        assert sld_sz is not None and sld_sz.get("cx") == "9144000" and sld_sz.get("cy") == "6858000"
        # Read slides in presentation.xml order (slide numbers start after removed template slides)
        rels_root = LET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rid_map = {r.get("Id"): r.get("Target") for r in rels_root.findall(f"{{{_NS_REL}}}Relationship")}
        ordered_parts = [
            "ppt/" + rid_map[el.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")].lstrip("/")
            for el in pres.findall(f".//{{{_NS_P}}}sldIdLst/{{{_NS_P}}}sldId")
        ]
        # Native placeholders used & no opaque <p:bg> covering corporate master!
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

    # 1. Clone bespoke template slide 0 via create_pptx(clone_slide=0, replacements=..., slide_images=...)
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
    assert meta["slide_count"] == 2  # skip cover auto-triggered when cloning slide 0
    insp = inspect_pptx(deck, include_notes=True)
    all_txt = "\n".join(b["content"] for s in insp["slides"] for b in s["blocks"])
    assert "Project Helios" in all_txt
    assert "{{DECK_TITLE}}" not in all_txt
    assert "Custom cloned cover notes" in all_txt

    # 2. Mutate: duplicate_slide, add_slide (inherits corporate layouts & theme), replace_image, add_image, add_icon, update_theme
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
            {"op": "add_image", "slide_index": 2, "x_in": 8.0, "y_in": 4.2, "width_in": 3.5, "height_in": 2.0, "image_bytes": new_hero},
            {"op": "add_icon", "slide_index": 2, "icon": "shield_check", "x_in": 0.7, "y_in": 4.8, "size_in": 0.6},
            {"op": "update_theme", "colors": {"accent1": "#0066CC"}, "heading_font": "Trebuchet MS", "body_font": "Verdana"},
        ],
        provenance=prov,
        title="Project Helios v2",
    )
    assert m_meta["slide_count"] == 4
    verify_office_output_invariants(mut, original_bytes=deck, fmt="pptx", expected_provenance=prov)

    # Confirm cloned slide has its OWN distinct notesSlide part (never shared with slide 0!)
    with zipfile.ZipFile(io.BytesIO(mut)) as zf:
        notes_targets = []
        for rp in [k for k in zf.namelist() if k.startswith("ppt/slides/_rels/")]:
            root = LET.fromstring(zf.read(rp))
            for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
                if (rel.get("Type") or "").endswith("/notesSlide"):
                    notes_targets.append((rp, rel.get("Target")))
        # Every slide's notesSlide target must be unique (never double-linked!)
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
    # Verify runtime zipapp bundle includes the new modules
    bundle_bytes = base64.b64decode(_runtime_bundle_b64())
    with zipfile.ZipFile(io.BytesIO(bundle_bytes)) as zf:
        names = set(zf.namelist())
        assert {"pptx_icons.py", "pptx_templates.py", "pptx_builder.py", "office.py", "office_worker.py"}.issubset(names)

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


def _rezip(parts: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for k in sorted(parts):
            zf.writestr(k, parts[k])
    return buf.getvalue()


def _unzip(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        return {k: zf.read(k) for k in zf.namelist()}


def test_audit_h2_internal_slide_links_custshow_sectionlst_and_dangling_invariant():
    """H2 + Low: cloning slides with internal slide links, <p:custShowLst>, and <p14:sectionLst>
    must produce zero dangling rels and zero empty <p:ext>; verify_office_output_invariants must reject dangling rels."""
    prov = _prov()

    parts = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    # Add slide2 with internal link back to slide1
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
    parts["ppt/presentation.xml"] = parts["ppt/presentation.xml"].replace(
        b"</p:sldIdLst>",
        b'<p:sldId id="257" r:id="rId3"/></p:sldIdLst>'
        b'<p:custShowLst><p:custShow name="Exec" id="0"><p:sldLst><p:sld r:id="rId2"/></p:sldLst></p:custShow></p:custShowLst>',
    ).replace(
        b"</p:presentation>",
        b'<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
        b'<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
        b'<p14:section name="Intro" id="{11111111-1111-1111-1111-111111111111}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section>'
        b"</p14:sectionLst></p:ext></p:extLst></p:presentation>",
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

    # Negative test: verify_office_output_invariants MUST reject dangling relationship!
    broken = dict(out_parts)
    first_srel = next(k for k in broken if k.startswith("ppt/slides/_rels/"))
    broken[first_srel] = broken[first_srel].replace(
        b"</Relationships>",
        b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide999.xml"/></Relationships>',
    )
    with pytest.raises(ValueError, match="dangling relationship"):
        verify_office_output_invariants(_rezip(broken), fmt="pptx", expected_provenance=prov)


@pytest.mark.parametrize("preset", ["institutional", "midnight", "forest", "burgundy", "cobalt_dark"])
def test_audit_h3_add_slide_preserves_builtin_themes(preset: str):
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


def test_audit_m2_template_client_metadata_stripped_while_mip_preserved():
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


def test_audit_m3_replace_image_purges_old_media_svgblip_link_and_crop():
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
        b"</a:ext></a:extLst></a:blip><a:srcRect l=\"25000\" t=\"10000\" r=\"25000\" b=\"10000\"/>",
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


def test_audit_m4_dotm_and_xltm_sanitizer_content_types():
    """M4: Word .dotm and Excel .xltm macro templates must downgrade to Word/Excel main ContentTypes, never PPTX."""
    from sandbox_mcp.office import create_docx, create_xlsx, mutate_docx, mutate_xlsx

    prov = _prov()
    docx_b, _ = create_docx(title="Word Tpl", sections=[{"heading": "H", "text": "Body"}], provenance=prov)
    dp = _unzip(docx_b)
    dp["[Content_Types].xml"] = dp["[Content_Types].xml"].replace(
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        b"application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
    )
    dotm = _rezip(dp)
    mut_d, _ = mutate_docx(dotm, [{"op": "replace_text", "find": "Body", "replace": "Updated"}], provenance=prov)
    verify_office_output_invariants(mut_d, fmt="docx", expected_provenance=prov)
    ct_d = _unzip(mut_d)["[Content_Types].xml"].decode()
    assert "wordprocessingml.document.main+xml" in ct_d
    assert "presentationml" not in ct_d

    xlsx_b, _ = create_xlsx(title="XL Tpl", tables=[{"name": "Summary", "columns": ["A"], "rows": [[1]]}], provenance=prov)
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


def test_audit_m5_m6_m7_m8_m9_and_low_fixes():
    """Verify multi-master dark layouts (M5), heavy 40-slide inspect budget + template_only (M6),
    persistent custom brand fonts + sfnt guard (M7), Comparison + Picture-with-Caption + logo placement (M8),
    clone edit warnings (M9), MPO JPEG, long layout truncation, slidenum field, and geometry clamping."""
    import json

    from sandbox_mcp.pptx_builder import _render_chart_png, resolve_theme
    from sandbox_mcp.pptx_templates import inspect_pptx_template, validate_font_bytes

    prov = _prov()

    # M5: Multi-master template with dark Master 2

    parts = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    parts["ppt/slideMasters/slideMaster2.xml"] = (
        parts["ppt/slideMasters/slideMaster1.xml"]
        .replace(b'bg1="lt1" tx1="dk1"', b'bg1="dk1" tx1="lt1"')
        .replace(b'r:id="rId1"', b'r:id="rId1"')
    )
    # Minimal Master 2 pointing to slideLayout7 (Dark Title Only)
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
        sections=[{"heading": "Dark Metric", "layout": "Dark Title Only", "metrics": [{"label": "ARR", "value": "$10M"}]}],
        provenance=prov,
        template_bytes=_rezip(parts),
    )
    mm_parts = _unzip(mm_deck)
    dark_slide_xml = mm_parts["ppt/slides/slide3.xml"].decode()
    assert "FFFFFF" in dark_slide_xml  # light foreground on dark second master!

    # M6: Heavy 40-slide deck keeps full template_info + template_only mode works
    heavy_sections = [
        {"heading": f"Slide {i + 1}", "bullets": [f"Detailed analytical point {j} " + ("x" * 120) for j in range(6)]}
        for i in range(40)
    ]
    heavy_deck, _ = create_pptx(title="Heavy 40", sections=heavy_sections, provenance=prov, template_bytes=_build_corporate_template())
    insp_heavy = inspect_pptx(heavy_deck)
    assert len(json.dumps(insp_heavy)) <= 48_000
    assert "layouts" in insp_heavy["template_info"] and "theme" in insp_heavy["template_info"]
    insp_tpl_only = inspect_pptx(heavy_deck, template_only=True)
    assert insp_tpl_only["slides"] == []
    assert insp_tpl_only["template_info"]["layout_count"] == 6

    # M7: sfnt validation + multi-chart persistent font registration
    with pytest.raises(ValueError, match="TrueType"):
        validate_font_bytes(b"NOT_A_FONT_HEADER" * 10)
    assert validate_font_bytes(b"\x00\x01\x00\x00" + b"\x00" * 64) == ".ttf"
    assert validate_font_bytes(b"OTTO" + b"\x00" * 64) == ".otf"
    th = resolve_theme("institutional")
    chart = {"type": "bar", "title": "Rev", "labels": ["Q1", "Q2"], "series": [{"name": "s", "values": [10, 20]}]}
    p1 = _render_chart_png(chart, 5_000_000, 3_000_000, th)
    p2 = _render_chart_png(chart, 5_000_000, 3_000_000, th)
    assert p1 and p1 == p2

    # M8: Comparison layout pairing, Picture-with-Caption role, light cover logo, content logo overlap avoidance
    p8 = _unzip(_build_corporate_template())
    # Turn layout 4 into Comparison (4 body placeholders: left hdr, left body, right hdr, right body)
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
    # Make layout 6 Picture with Caption (must be role='picture', not 'two_column')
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
    # Light-grey cover background should choose light-surface logo (brand_logo1), not dark-surface logo
    p8["ppt/slideLayouts/slideLayout1.xml"] = p8["ppt/slideLayouts/slideLayout1.xml"].replace(b'val="003A70"', b'val="F2F2F2"')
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
    # Cover uses light logo (`brand_logo1`), not dark logo (`brand_logo_dark`)
    assert "brand_logo1" in op8["ppt/slides/_rels/slide2.xml.rels"].decode()
    # Comparison slide populated idx=1,2,3,4 (both left & right columns!)
    s_comp = op8["ppt/slides/slide3.xml"].decode()
    assert 'idx="1"' in s_comp and 'idx="2"' in s_comp and 'idx="3"' in s_comp and 'idx="4"' in s_comp
    # Slide number on Title and Content uses real OOXML <a:fld type="slidenum">
    s_fb = op8["ppt/slides/slide4.xml"].decode()
    assert 'type="slidenum"' in s_fb

    # M9: Zero-hit clone edits emit clear warnings (never silent)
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

    # Low: NaN geometry & huge JSON integers (10**400) rejected cleanly; finite floats clamp without OverflowError (L3)
    with pytest.raises(ValueError, match="finite number"):
        mutate_pptx(out8, [{"op": "add_icon", "slide_index": 0, "icon": "target", "x_in": float("nan")}], provenance=prov)
    with pytest.raises(ValueError, match="finite number"):
        mutate_pptx(out8, [{"op": "add_icon", "slide_index": 0, "icon": "target", "x_in": 10**400}], provenance=prov)
    clamped_mut, _ = mutate_pptx(
        out8,
        [{"op": "add_icon", "slide_index": 0, "icon": "target", "x_in": 1e308, "y_in": -1e308, "size_in": 1e308}],
        provenance=prov,
    )
    verify_office_output_invariants(clamped_mut, original_bytes=out8, fmt="pptx", expected_provenance=prov)


def test_audit_v2_n1_n2_n3_n4_n5_n6_and_l1_to_l6():
    """Comprehensive regressions for v2 re-audit findings N1-N6 and L1-L6."""
    from pathlib import Path

    from sandbox_mcp.office import create_docx, mutate_docx
    from sandbox_mcp.pptx_builder import _render_chart_png, resolve_theme
    from sandbox_mcp.pptx_templates import inspect_pptx_template

    prov = _prov()

    # N1: Pre-existing dangling rels in DOCX/PPTX, case-mismatched targets, and literal `%20` filenames must succeed
    docx_b, _ = create_docx(title="Doc", sections=[{"heading": "H", "text": "Hello world"}], provenance=prov)
    dp = _unzip(docx_b)
    dp["word/_rels/document.xml.rels"] = dp["word/_rels/document.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/gone.png"/></Relationships>',
    )
    docx_stray = _rezip(dp)
    mut_d, _ = mutate_docx(docx_stray, [{"op": "replace_text", "find": "Hello", "replace": "Updated"}], provenance=prov)
    verify_office_output_invariants(mut_d, original_bytes=docx_stray, fmt="docx", expected_provenance=prov)

    pp = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    pp["ppt/media/hero%20photo.jpg"] = pp.pop("ppt/media/sample_only.jpg")
    pp["ppt/slides/_rels/slide1.xml.rels"] = pp["ppt/slides/_rels/slide1.xml.rels"].replace(
        b"../media/sample_only.jpg", b"../media/hero%20photo.jpg"
    ).replace(
        b"</Relationships>",
        b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/preexisting_missing.png"/></Relationships>',
    )
    pp["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = pp["ppt/slideMasters/_rels/slideMaster1.xml.rels"].replace(
        b"../media/corp_master_logo.png", b"../media/CORP_MASTER_LOGO.PNG"
    )
    tpl_edge = _rezip(pp)
    mut_e, _ = mutate_pptx(tpl_edge, [{"op": "replace_text", "find": "{{DECK_TITLE}}", "replace": "OK"}], provenance=prov)
    verify_office_output_invariants(mut_e, original_bytes=tpl_edge, fmt="pptx", expected_provenance=prov)
    cloned_e, _ = create_pptx(title="Pct", sections=[{"clone_slide": 0}], provenance=prov, template_bytes=tpl_edge)
    verify_office_output_invariants(cloned_e, original_bytes=tpl_edge, fmt="pptx", expected_provenance=prov)
    assert "ppt/media/hero%20photo.jpg" in _unzip(cloned_e)
    # Non-cloned creation must prune orphan sample media even when named with `%20`
    fresh_e, _ = create_pptx(
        title="NoPctOrphan",
        sections=[{"heading": "Fresh", "bullets": ["Clean"]}],
        provenance=prov,
        template_bytes=tpl_edge,
    )
    verify_office_output_invariants(fresh_e, original_bytes=tpl_edge, fmt="pptx", expected_provenance=prov)
    assert "ppt/media/hero%20photo.jpg" not in _unzip(fresh_e)

    # N2: 30-layout template does not starve slides in default inspect, and template_only=True lists all 30 layouts
    p30 = _unzip(_build_corporate_template(is_potx=False, zero_slides=False))
    extra_m_rels, extra_m_lids, extra_cts = [], [], []
    base_lay3 = p30["ppt/slideLayouts/slideLayout3.xml"]
    base_lay3_r = p30["ppt/slideLayouts/_rels/slideLayout3.xml.rels"]
    for i in range(7, 31):
        p30[f"ppt/slideLayouts/slideLayout{i}.xml"] = base_lay3.replace(b'name="Title and Content"', f'name="Custom Layout {i}"'.encode())
        p30[f"ppt/slideLayouts/_rels/slideLayout{i}.xml.rels"] = base_lay3_r
        extra_m_rels.append(
            f'<Relationship Id="rId{20 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{i}.xml"/>'
        )
        extra_m_lids.append(f'<p:sldLayoutId id="{2147483700 + i}" r:id="rId{20 + i}"/>')
        extra_cts.append(
            f'<Override PartName="/ppt/slideLayouts/slideLayout{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        )
    p30["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = p30["ppt/slideMasters/_rels/slideMaster1.xml.rels"].replace(
        b"</Relationships>", "".join(extra_m_rels).encode() + b"</Relationships>"
    )
    p30["ppt/slideMasters/slideMaster1.xml"] = p30["ppt/slideMasters/slideMaster1.xml"].replace(
        b"</p:sldLayoutIdLst>", "".join(extra_m_lids).encode() + b"</p:sldLayoutIdLst>"
    )
    p30["[Content_Types].xml"] = p30["[Content_Types].xml"].replace(b"</Types>", "".join(extra_cts).encode() + b"</Types>")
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

    # N4: Dark custom Brand Kit (with custom chart_palette!), template + Brand Kit override, AND external theme1 edit invalidation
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
            {"op": "add_slide", "heading": "More Numbers", "table": {"columns": ["A", "B"], "rows": [["y", 2]]}},
        ],
        provenance=prov,
    )
    verify_office_output_invariants(dark_mut, original_bytes=dark_deck, fmt="pptx", expected_provenance=prov)
    dm = _unzip(dark_mut)
    # Original divider (slide2) and added divider (slide4) share exact dark cover_bg + accent; footer preserved on slide5!
    assert '<a:srgbClr val="070C15"/>' in dm["ppt/slides/slide2.xml"].decode()
    assert '<a:srgbClr val="070C15"/>' in dm["ppt/slides/slide4.xml"].decode()
    assert '<a:srgbClr val="F59E0B"/>' in dm["ppt/slides/slide4.xml"].decode()
    assert "DARK CORP CONFIDENTIAL" in dm["ppt/slides/slide5.xml"].decode()

    # N4b: Template + Brand Kit override (accent/font/footer) persists on add_slide, and external theme1 edit invalidates it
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

    # External PowerPoint edit to theme1.xml invalidates persisted ConclaveDeckTheme so new theme wins
    ext_parts = _unzip(tpl_brand_deck)
    ext_parts["ppt/theme/theme1.xml"] = ext_parts["ppt/theme/theme1.xml"].replace(b"C8102E", b"16A34A")
    ext_mut, _ = mutate_pptx(
        _rezip(ext_parts),
        [{"op": "add_slide", "heading": "After External Edit", "metrics": [{"label": "EBITDA", "value": "$2M"}]}],
        provenance=prov,
    )
    s_ext = _unzip(ext_mut)["ppt/slides/slide4.xml"].decode()
    assert "ACME OVERRIDE FOOTER" not in s_ext

    # N5: Logo avoids populated title/ftr/sldNum placeholders (relocates to free bottom_left on standard Office layout,
    # and omits with warning when all 4 corners collide!)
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

    # If footer spans bottom_left too, all 4 corners collide and logo is omitted with warning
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

    # N6: Strip ppt/changesInfos/*, customXml/*, ppt/tags/* and <p:custDataLst>
    pm2 = _unzip(_build_corporate_template(is_potx=True, include_mip=True))
    pm2["ppt/changesInfos/changesInfo1.xml"] = b'<?xml version="1.0"?><chg name="PRIORCLIENT-chg"/>'
    pm2["customXml/item1.xml"] = b'<?xml version="1.0"?><p>PRIORCLIENT-sp</p>'
    pm2["ppt/tags/tag1.xml"] = b'<?xml version="1.0"?><p:tagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tag name="X" val="PRIORCLIENT-tag"/></p:tagLst>'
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
    out_n6, _ = create_pptx(title="Clean N6", sections=[{"heading": "H", "bullets": ["x"]}], provenance=prov, template_bytes=_rezip(pm2))
    verify_office_output_invariants(out_n6, original_bytes=_rezip(pm2), fmt="pptx", expected_provenance=prov)
    on6 = _unzip(out_n6)
    assert not any(b"PRIORCLIENT" in v for v in on6.values())
    assert "custDataLst" not in on6["ppt/presentation.xml"].decode()

    # L1: Layout with overrideClrMapping and NO <p:bg> of its own resolves dark bg from master's schemeClr bg1
    pl1 = _unzip(_build_corporate_template())
    pl1["ppt/slideLayouts/slideLayout5.xml"] = pl1["ppt/slideLayouts/slideLayout5.xml"].replace(
        b"<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>",
        b'<p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>',
    )
    cat_l1 = inspect_pptx_template(pl1)
    to_l1 = next(l for l in cat_l1.layouts if l.name == "Title Only")
    assert to_l1.bg_hex == "102030"

    # L4: duplicate_slide preserves valid slide-to-slide hyperlinks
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
        b'<a:rPr lang="en-US"/>', b'<a:rPr lang="en-US"><a:hlinkClick r:id="rId5" action="ppaction://hlinksldjump"/></a:rPr>'
    )
    pl4["ppt/presentation.xml"] = pl4["ppt/presentation.xml"].replace(b"</p:sldIdLst>", b'<p:sldId id="257" r:id="rId3"/></p:sldIdLst>')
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

    # L5: Picture with Caption side-title layout content_box does not overlap title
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
    assert pic_l5.content_box[0] >= 4_200_000  # right of the side title (600k + 3.6M = 4.2M)!

    # L6: Real custom TTF font passed into _render_chart_png across 3 charts
    bundled_ttf = Path(__file__).resolve().parents[1] / "src" / "sandbox_mcp" / "fonts" / "DejaVuSans.ttf"
    if bundled_ttf.exists():
        fbytes = bundled_ttf.read_bytes()
        th = resolve_theme("institutional")
        ch = {"type": "bar", "title": "FontTest", "labels": ["A", "B"], "series": [{"name": "s", "values": [1, 2]}]}
        imgs_f = [_render_chart_png(ch, 5_000_000, 3_000_000, th, custom_fonts=[("Brand.ttf", fbytes)]) for _ in range(3)]
        assert all(imgs_f) and imgs_f[0] == imgs_f[1] == imgs_f[2]



def _build_pack_with_accessible_icon_sheet() -> bytes:
    """Build a realistic corporate `.potx` slide pack containing an Icon Library slide with:
    1. A grouped DrawingML vector icon (`<p:grpSp>`) with accessibility `title` + `descr` and an internal hyperlink
    2. A PowerPoint 2016+ SVG icon (`<p:pic>` with `<asvg:svgBlip>` + PNG fallback) paired with a caption box below
    3. A custom vector `<p:sp><a:custGeom>` icon with accessibility `descr`
    4. An unlabeled decorative rectangle that must NOT be harvested.
    """
    parts = _unzip(_build_corporate_template(is_potx=True, zero_slides=False))
    svg_bytes = (
        b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
        b'<path d="M12 2L4 5v6c0 5 3.5 9.7 8 11 4.5-1.3 8-6 8-11V5l-8-3z" fill="#003A70"/></svg>'
    )
    png_bytes = _make_png(64, 64, color=(0, 58, 112))
    parts["ppt/media/cyber_shield.svg"] = svg_bytes
    parts["ppt/media/cyber_shield.png"] = png_bytes
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Default Extension="svg" ContentType="image/svg+xml"/>'
        b'<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        b"</Types>",
    )
    parts["ppt/slides/slide2.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        b'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">'
        b"<p:cSld><p:spTree>"
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        # Title placeholder identifying this as an Icon Library slide
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="500000" y="300000"/><a:ext cx="10000000" cy="600000"/></a:xfrm></p:spPr>'
        b"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Brand Icons - Operations &amp; Security</a:t></a:r></a:p></p:txBody></p:sp>"
        # 1. Grouped vector icon with alt text + internal hyperlink that must be scrubbed on clone
        b'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Group 42" title="Supply Chain" '
        b'descr="Global supply chain and logistics delivery truck">'
        b'<a:hlinkClick r:id="rId9"/></p:cNvPr><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        b'<p:grpSpPr><a:xfrm><a:off x="800000" y="1500000"/><a:ext cx="600000" cy="600000"/>'
        b'<a:chOff x="0" y="0"/><a:chExt cx="600000" cy="600000"/></a:xfrm></p:grpSpPr>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="11" name="TruckBody"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="50000" y="150000"/><a:ext cx="400000" cy="300000"/></a:xfrm>'
        b'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="003A70"/></a:solidFill></p:spPr></p:sp>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="12" name="TruckWheel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="100000" y="420000"/><a:ext cx="120000" cy="120000"/></a:xfrm>'
        b'<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="C8102E"/></a:solidFill></p:spPr></p:sp>'
        b"</p:grpSp>"
        # 2. SVG + PNG picture icon with generic name, paired with caption text box directly underneath
        b'<p:pic><p:nvPicPr><p:cNvPr id="20" name="Picture 4"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        b'<p:blipFill><a:blip r:embed="rId2"><a:extLst>'
        b'<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rId3"/></a:ext>'
        b"</a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>"
        b'<p:spPr><a:xfrm><a:off x="2500000" y="1500000"/><a:ext cx="600000" cy="600000"/></a:xfrm>'
        b'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
        b'<p:sp><p:nvSpPr><p:cNvPr id="21" name="TextBox 7"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="2350000" y="2180000"/><a:ext cx="900000" cy="300000"/></a:xfrm>'
        b'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        b"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Cyber Shield</a:t></a:r></a:p></p:txBody></p:sp>"
        # 3. Single custGeom vector icon with accessibility descr
        b'<p:sp><p:nvSpPr><p:cNvPr id="30" name="Freeform 9" descr="ESG sustainability leaf"/>'
        b"<p:cNvSpPr/><p:nvPr/></p:nvSpPr>"
        b'<p:spPr><a:xfrm><a:off x="4200000" y="1500000"/><a:ext cx="600000" cy="600000"/></a:xfrm>'
        b'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="24000" b="24000"/>'
        b'<a:pathLst><a:path w="24000" h="24000"><a:moveTo><a:pt x="12000" y="2000"/></a:moveTo>'
        b'<a:lnTo><a:pt x="20000" y="20000"/></a:lnTo><a:lnTo><a:pt x="4000" y="20000"/></a:lnTo><a:close/></a:path></a:pathLst>'
        b'</a:custGeom><a:solidFill><a:srgbClr val="16A34A"/></a:solidFill></p:spPr></p:sp>'
        # 4. Unlabeled decorative rectangle (must NOT be harvested!)
        b'<p:sp><p:nvSpPr><p:cNvPr id="40" name="Rectangle 99"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="6000000" y="1500000"/><a:ext cx="500000" cy="500000"/></a:xfrm>'
        b'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></p:spPr></p:sp>'
        b"</p:spTree></p:cSld></p:sld>"
    )
    parts["ppt/slides/_rels/slide2.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout5.xml"/>'
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/cyber_shield.png"/>'
        b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/cyber_shield.svg"/>'
        b'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide1.xml"/>'
        b"</Relationships>"
    )
    parts["ppt/presentation.xml"] = parts["ppt/presentation.xml"].replace(
        b"</p:sldIdLst>",
        b'<p:sldId id="257" r:id="rId9"/></p:sldIdLst>',
    )
    parts["ppt/_rels/presentation.xml.rels"] = parts["ppt/_rels/presentation.xml.rels"].replace(
        b"</Relationships>",
        b'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>',
    )
    return _rezip(parts)


def test_accessible_corporate_icon_harvesting_and_cloning():
    from sandbox_mcp.office import inspect_pptx_template_bytes
    from sandbox_mcp.pptx_templates import search_harvested_icons

    prov = _prov()
    pack_bytes = _build_pack_with_accessible_icon_sheet()

    # 1. Inspect harvests all 3 accessible icons (vector_group, svg_picture via caption, vector_shape) and ignores unlabeled rect
    cat_dict = inspect_pptx_template_bytes(pack_bytes, filename="Acme_Pack.potx")
    assert cat_dict["icon_count"] == 3
    by_id = {ic["id"]: ic for ic in cat_dict["icons"]}
    assert set(by_id) == {"supply_chain", "cyber_shield", "esg_sustainability_leaf"}
    assert by_id["supply_chain"]["kind"] == "vector_group"
    assert "logistics" in by_id["supply_chain"]["alt_text"].lower()
    assert by_id["cyber_shield"]["kind"] == "svg_picture"
    assert by_id["esg_sustainability_leaf"]["kind"] == "vector_shape"
    assert any(s.get("is_icon_sheet") and s.get("icon_count") == 3 for s in cat_dict["sample_slides"])

    # Search by accessibility alt text works!
    hits = search_harvested_icons(cat_dict["icons"], "logistics truck")
    assert hits and hits[0]["id"] == "supply_chain"

    # 2. create_pptx automatically clones corporate icons (with SVG + PNG + grpSp + custGeom), scrubs hyperlinks,
    # deduplicates repeated SVG icons, prunes the template icon-sheet slide, and falls back to built-in for unknown icons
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
                "callout": {"title": "Security", "text": "All controls verified.", "icon": "pack:cyber_shield"},
            },
        ],
        provenance=prov,
        template_bytes=pack_bytes,
    )
    verify_office_output_invariants(out, original_bytes=pack_bytes, fmt="pptx", expected_provenance=prov)
    assert set(meta.get("pack_icons_used") or []) == {"supply_chain", "cyber_shield", "esg_sustainability_leaf"}
    out_parts = _unzip(out)
    # Template's icon-sheet slide pruned -> 3 slides total (cover + 2 content)
    assert meta["slide_count"] == 3
    # SVG content type registered and SVG media deduplicated to ONE copy despite 3 uses of cyber_shield!
    assert 'Extension="svg" ContentType="image/svg+xml"' in out_parts["[Content_Types].xml"].decode()
    svg_files = [k for k in out_parts if k.startswith("ppt/media/") and k.endswith(".svg")]
    assert len(svg_files) == 1
    # Cloned grpSp had its internal hyperlink scrubbed & accessibility descr preserved
    from sandbox_mcp.office import _pptx_ordered_slide_parts

    out_slides = [sp for _, _, sp in _pptx_ordered_slide_parts(out_parts)]
    s2_xml = out_parts[out_slides[1]].decode()
    assert "hlinkClick" not in s2_xml
    assert "Global supply chain and logistics delivery truck" in s2_xml
    assert "svgBlip" in s2_xml

    # 3. mutate_pptx with pack_template_bytes clones corporate icons via add_icon and add_slide
    mut, mut_meta = mutate_pptx(
        out,
        [
            {"op": "add_icon", "slide_index": 1, "icon": "pack:cyber_shield", "x_in": 10.5, "y_in": 1.2, "size_in": 0.6},
            {"op": "add_slide", "heading": "Supply Chain Deep Dive", "metrics": [{"label": "Fulfillment", "value": "98%", "icon": "supply_chain"}]},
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


def test_phase2_audit_m5_m6_m7_icon_safety_and_invariants():
    """M5 (duplicate shape IDs, custDataLst/imgLayer/AlternateContent scrubbing & invariant checks),
    M6 (EMF picture rejected at harvest time + warning on missed pack: icon), and
    M7 (mutate_pptx add_icon('target') on ordinary deck does not hijack 'Target Market')."""
    from sandbox_mcp.office import _pptx_ordered_slide_parts
    from sandbox_mcp.pptx_templates import inspect_pptx_template

    prov = _prov()
    base_bytes = _build_corporate_template(is_potx=False)
    parts = _unzip(base_bytes)

    # Inject tricky icons onto slide 1:
    # 1. TWO vector shapes with the EXACT SAME shape_id="777" ("Alpha Icon" and "Beta Icon") (M5)
    # 2. A vector shape carrying <p:custDataLst><p:tags r:id="rId99"/></p:custDataLst> and <a:extLst><a14:imgProps/></a:extLst> (M5)
    # 3. A shape wrapped in <mc:AlternateContent Requires="a14"> (M5 -> rejected at harvest!)
    # 4. A <p:pic> pointing at an EMF file (M6 -> rejected at harvest!)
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
    s1_xml = parts["ppt/slides/slide1.xml"].decode().replace("</p:spTree>", dup_alpha + dup_beta + bad_mc + bad_emf + "</p:spTree>")
    parts["ppt/slides/slide1.xml"] = s1_xml.encode()
    pack_bytes = _rezip(parts)

    cat = inspect_pptx_template(parts)
    by_id = {ic.icon_id: ic for ic in cat.icons}
    assert "alpha_star" in by_id
    assert "beta_diamond" in by_id
    # M5 & M6: AlternateContent and EMF icons MUST NOT be harvested/advertised!
    assert "bad_alternate" not in by_id
    assert "legacy_emf" not in by_id

    # Clone BOTH duplicate-id shapes (Beta must clone diamond, NOT Alpha's star!), plus test missed pack: icon warning (M6)
    out, meta = create_pptx(
        title="Audit Icon Verification",
        sections=[
            {
                "heading": "Icon Clone Check",
                "icon_items": [
                    {"icon": "pack:beta_diamond", "heading": "Beta", "text": "Should clone diamond."},
                    {"icon": "pack:alpha_star", "heading": "Alpha", "text": "Should scrub extra metadata cleanly."},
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
    # M6: missed pack:nonexistent_bank emits an explicit warning!
    assert any("nonexistent_bank" in w for w in (meta.get("warnings") or []))

    # M5: verify_office_output_invariants rejects broken custDataLst / imgLayer / undeclared mc:Choice
    bad_parts = _unzip(out)
    bad_parts[out_slides[1]] = s2_xml.replace(
        "</p:spTree>",
        '<p:sp><p:nvSpPr><p:cNvPr id="999" name="Bad"/><p:cNvSpPr><a:spLocks/></p:cNvSpPr><p:nvPr>'
        "<p:custDataLst/></p:nvPr></p:nvSpPr><p:spPr/></p:sp></p:spTree>",
    ).encode()
    with pytest.raises(ValueError, match="custDataLst"):
        verify_office_output_invariants(_rezip(bad_parts), fmt="pptx")

    # M7: mutate_pptx add_icon('target') on an ordinary deck with a shape named 'Target Market' uses built-in 'target',
    # NOT the deck's own shape!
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
    ord_parts[ord_slides[1]] = ord_parts[ord_slides[1]].decode().replace("</p:spTree>", target_shape + "</p:spTree>").encode()
    ordinary2 = _rezip(ord_parts)

    mut_ord, mut_meta = mutate_pptx(
        ordinary2,
        [{"op": "add_icon", "slide_index": 1, "icon": "target", "x_in": 9.5, "y_in": 1.4}],
        provenance=prov,
    )
    verify_office_output_invariants(mut_ord, original_bytes=ordinary2, fmt="pptx", expected_provenance=prov)
    assert mut_meta["operations_applied"][0]["icon"] == "target"
    assert mut_meta["operations_applied"][0].get("icon_source") != "slide_pack"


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
    # 20" x 11.25" canvas (1.5x standard 16:9)
    parts["ppt/presentation.xml"] = parts["ppt/presentation.xml"].replace(
        b'cx="12192000" cy="6858000"', b'cx="18288000" cy="10287000"'
    )
    # Office 2007 default theme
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
        b"</a:fontScheme><a:fmtScheme name=\"Office\"/></a:themeElements></a:theme>"
    )
    # Master with warm tan background + bottom-right static footer text ("CANVA CORPORATION")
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
    # Remove unused extra layouts from base helper so only BLANK (layout1) and CUSTOM_9 (layout2) exist
    for k in list(parts.keys()):
        if re.fullmatch(r"ppt/slideLayouts/(?:_rels/)?slideLayout[3-9]\.xml(?:\.rels)?", k):
            parts.pop(k, None)
    # Layout 1: BLANK with mid-slide stale ftr/sldNum placeholders (y=6.95 in)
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
    # Layout 2: Unused CUSTOM_9 banner layout (narrow 6.78" title beside tiny 1.53"-tall header body)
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
    # Sample slide 1 using BLANK layout with Canva cover display text + warm palette shapes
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
    from sandbox_mcp.office import _pptx_ordered_slide_parts
    from sandbox_mcp.pptx_builder import _fmt_val
    from sandbox_mcp.pptx_templates import contrast_ratio, inspect_pptx_template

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
    # Every chart/step accent color must be visible on BOTH warm canvas AND ivory cards (no white-on-white!)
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
    # Cloned cover headlines were auto-fitted down from 9600/15581 with normAutofit
    s1 = parts[ordered[0]].decode()
    assert "normAutofit" in s1
    assert 'sz="15581"' not in s1
    # Slide 2 uses 1.5x scaled typography (>= 30pt title) and does NOT drop footer in middle of slide
    s2 = parts[ordered[1]].decode()
    assert 'name="HeaderAccentPill"' in s2
    assert 'type="ftr"' not in s2
    # Slide 3 wide 7-col table stacked full-width above 2-col highlights strip
    s3 = parts[ordered[2]].decode()
    assert 'name="TblSideTextL"' in s3 and 'name="TblSideTextR"' in s3

    # Master footer replacement with include_masters=True updates & auto-fits master text cleanly
    mut, mut_meta = mutate_pptx(
        out,
        [{"op": "replace_text", "find": "CANVA CORPORATION", "replace": "CONCLAVE INSTITUTIONAL MARKETS", "include_masters": True}],
        provenance=prov,
    )
    verify_office_output_invariants(mut, original_bytes=out, fmt="pptx", expected_provenance=prov)
    m_xml = _unzip(mut)["ppt/slideMasters/slideMaster1.xml"].decode()
    assert "CONCLAVE INSTITUTIONAL MARKETS" in m_xml and "CANVA CORPORATION" not in m_xml
    assert "normAutofit" in m_xml
    assert mut_meta["qa"]["passed"] is True


def test_pptx_qa_engine_detects_defects_and_preview_renders_images():
    """Verify `audit_pptx_layout` catches overlap/overflow/out-of-bounds/invisible-accent/contrast bugs
    and `preview_pptx_slides` renders valid PNG/JPEG images + QA report offline."""
    import base64

    from sandbox_mcp.office import preview_pptx_slides
    from sandbox_mcp.pptx_qa import audit_pptx_layout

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
                "bullets": ["**Growth:** Strong enterprise bookings.", "**Margin:** Operating leverage improved."],
                "callout": {"title": "Outlook", "text": "FY27 guidance raised by 5%.", "tone": "positive"},
            }
        ],
        provenance=prov,
    )
    assert clean_meta["qa"]["passed"] is True
    assert clean_meta["qa"]["score"] == 100

    # Render slides offline via preview_pptx_slides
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

    # Inject intentional defects (overlapping + overflowing + out-of-bounds + low-contrast + invisible accent bar)
    bad_parts = _unzip(clean_bytes)
    bad_s2 = bad_parts["ppt/slides/slide2.xml"].decode()
    defects_xml = (
        # Overlapping overflowing headline extending past bottom edge
        '<p:sp><p:nvSpPr><p:cNvPr id="901" name="BadOverflow"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="600000" y="6200000"/><a:ext cx="2500000" cy="400000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>'
        '<a:p><a:r><a:rPr lang="en-US" sz="4800" b="1"><a:solidFill><a:srgbClr val="0D1426"/></a:solidFill></a:rPr>'
        '<a:t>MASSIVE OVERFLOWING COLLIDING HEADLINE TEXT BEYOND SLIDE BOTTOM</a:t></a:r></a:p></p:txBody></p:sp>'
        # Invisible accent bar matching card surface 131C31
        '<p:sp><p:nvSpPr><p:cNvPr id="902" name="StepBar_Invisible"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="800000" y="1500000"/><a:ext cx="1500000" cy="42000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="131C31"/></a:solidFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
    )
    bad_parts["ppt/slides/slide2.xml"] = bad_s2.replace("</p:spTree>", defects_xml + "</p:spTree>").encode()
    bad_qa = audit_pptx_layout(bad_parts)
    codes = {iss["code"] for iss in bad_qa["issues"]}
    assert bad_qa["passed"] is False
    assert bad_qa["high_count"] >= 2
    assert {"text_overflow", "out_of_bounds", "low_contrast", "invisible_accent"} <= codes


def test_v1_audit_fixes_bodypr_order_qa_accuracy_render_bounds_and_theme_detection():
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
    from sandbox_mcp.pptx_builder import THEMES, theme_from_template_catalog
    from sandbox_mcp.pptx_qa import audit_pptx_layout
    from sandbox_mcp.pptx_render import render_pptx_slides
    from sandbox_mcp.pptx_templates import _NS_A, _NS_P, inspect_pptx_template

    prov = _prov()

    # L7: All 7 presets score 100/100 with full mix including 5-stage process timeline + date labels
    full_sections = [
        {
            "heading": "Executive Summary",
            "kicker": "OVERVIEW",
            "bullets": ["**Revenue:** up 12% YoY", "Costs held flat across desks"],
            "callout": {"title": "Decision", "text": "Approve revised Q1 risk budget.", "tone": "positive", "icon": "check_circle"},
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
        _pb, pmeta = create_pptx(title="Preset Check", subtitle="IC", sections=full_sections, theme=pname, provenance=prov)
        assert pmeta["qa"]["score"] == 100 and pmeta["qa"]["passed"] is True, (pname, pmeta["qa"])

    # H2: CT_TextBodyProperties child order with prstTxWarp + scene3d + sp3d + extLst (non-vacuous: assert normAutofit inserted!)
    b0, _ = create_pptx(title="T", sections=[{"heading": "Short", "text": "Original short text"}], provenance=prov)
    p0 = _unzip(b0)
    s2 = LET.fromstring(p0["ppt/slides/slide2.xml"])
    for sp in s2.findall(f".//{{{_NS_P}}}sp"):
        if "Original short text" in "".join(t.text or "" for t in sp.findall(f".//{{{_NS_A}}}t")):
            # Shrink box height so long replacement genuinely triggers autofit (Low #4)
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
        [{"op": "replace_text", "find": "Original short text", "replace": "Very long replacement text " * 40}],
        provenance=prov,
    )
    order_rank = {"prstTxWarp": 0, "noAutofit": 1, "normAutofit": 1, "spAutoFit": 1, "scene3d": 2, "sp3d": 3, "flatTx": 3, "extLst": 4}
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

    # H3a + H3b + H3c + H3d: mismatched master footer idx, duplicate master text, mixed run sizes, showMasterSp="0"
    p_h3 = _unzip(b0)
    # Master has ftr idx="3" at 10pt and static text "ACME CORP"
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
    # Replace slide 2 spTree cleanly with ONLY our H3 test shapes (no pre-existing footer/body collisions)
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
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p>'
        '<a:r><a:rPr sz="3200" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>$9.5M </a:t></a:r>'
        '<a:r><a:rPr sz="1400"><a:solidFill><a:srgbClr val="334155"/></a:solidFill></a:rPr><a:t>captured of Q1 trading pipeline across three desks</a:t></a:r>'
        '</a:p></p:txBody></p:sp>'
    )
    for frag in (s2_extra, s2_extra_2, s2_extra_3):
        sp_tree_h3.append(LET.fromstring(frag.encode()))
    p_h3["ppt/slides/slide2.xml"] = LET.tostring(s2_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    qa_h3 = audit_pptx_layout(p_h3, slide_indices=[1])
    assert qa_h3["high_count"] == 0, qa_h3

    # H3d: layout showMasterSp="0" suppresses master shapes
    p_h3["ppt/slideLayouts/slideLayout1.xml"] = (
        p_h3["ppt/slideLayouts/slideLayout1.xml"].decode().replace("<p:sldLayout ", '<p:sldLayout showMasterSp="0" ', 1).encode()
    )
    qa_h3d = audit_pptx_layout(p_h3, slide_indices=[1])
    assert not any("master:" in i["shape"] for i in qa_h3d["issues"])

    # H3e: mutate_pptx scopes QA to touched slides only (pre-existing defect on slide 0 does not fail slide 1 edit)
    p_scope = _unzip(b0)
    bad_s1 = p_scope["ppt/slides/slide1.xml"].decode().replace(
        "</p:spTree>",
        '<p:sp><p:nvSpPr><p:cNvPr id="950" name="PreExistingOOB"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="600000" y="6700000"/><a:ext cx="4000000" cy="900000"/></a:xfrm></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>Untouched OOB</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>',
    )
    p_scope["ppt/slides/slide1.xml"] = bad_s1.encode()
    _, m_scope = mutate_pptx(
        _rezip(p_scope),
        [{"op": "replace_text", "slide_index": 1, "find": "Short", "replace": "Updated"}],
        provenance=prov,
    )
    assert m_scope["qa"].get("audited_slides") == [1]
    assert m_scope["qa"]["passed"] is True and m_scope["qa"]["high_count"] == 0

    # M2: 30-row overflowing table must be caught by QA
    _, mt = create_pptx(
        title="T",
        sections=[{"heading": "Big Table", "table": {"columns": ["Item", "Val"], "rows": [[f"Row {i}", str(i)] for i in range(30)]}}],
        provenance=prov,
    )
    assert mt["qa"]["passed"] is False
    assert any(i["code"] == "out_of_bounds" and i["severity"] == "high" for i in mt["qa"]["issues"])

    # M3: Unicode digit lIns="²" does not crash mutate or QA, and 2,000-shape slide finishes fast
    p_m3 = _unzip(b0)
    s2_m3 = LET.fromstring(p_m3["ppt/slides/slide2.xml"])
    for bp in s2_m3.findall(f".//{{{_NS_A}}}bodyPr"):
        bp.set("lIns", "²")
    p_m3["ppt/slides/slide2.xml"] = LET.tostring(s2_m3, xml_declaration=True, encoding="UTF-8", standalone=True)
    _, mm3 = mutate_pptx(_rezip(p_m3), [{"op": "replace_text", "find": "Short", "replace": "Safe"}], provenance=prov)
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
    p_perf["ppt/slides/slide2.xml"] = LET.tostring(s2p, xml_declaration=True, encoding="UTF-8", standalone=True)
    t0 = time.monotonic()
    audit_pptx_layout(p_perf)
    assert time.monotonic() - t0 < 5.0

    # M1 + L2: 100x picture extent, 1:50 tall canvas, 49MP PNG bomb, and bad custGeom w="abc"
    tiny_png = io.BytesIO()
    Image.new("RGB", (12, 12), (180, 40, 40)).save(tiny_png, "PNG")
    b_img, _ = mutate_pptx(
        b0,
        [{"op": "add_image", "slide_index": 1, "image_bytes": tiny_png.getvalue(), "x_in": 1, "y_in": 1, "width_in": 4, "height_in": 3}],
        provenance=prov,
    )
    p_pic = _unzip(b_img)
    spic = LET.fromstring(p_pic["ppt/slides/slide2.xml"])
    for pic in spic.findall(f".//{{{_NS_P}}}pic"):
        ext = pic.find(f".//{{{_NS_A}}}xfrm/{{{_NS_A}}}ext")
        if ext is not None:
            ext.set("cx", str(12_192_000 * 100))
            ext.set("cy", str(6_858_000 * 100))
    p_pic["ppt/slides/slide2.xml"] = LET.tostring(spic, xml_declaration=True, encoding="UTF-8", standalone=True)
    r100 = render_pptx_slides(_rezip(p_pic))
    assert len(r100["images"]) == 2

    p_tall = _unzip(b0)
    pres = LET.fromstring(p_tall["ppt/presentation.xml"])
    sz = pres.find(f"{{{_NS_P}}}sldSz")
    assert sz is not None
    sz.set("cx", "1000000")
    sz.set("cy", "50000000")
    p_tall["ppt/presentation.xml"] = LET.tostring(pres, xml_declaration=True, encoding="UTF-8", standalone=True)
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

    # M4: Dark explicit cover (7B5325) + inherited beige content slides (DFC7AB) + saturated blue shape (2563EB)
    b_m4, _ = create_pptx(
        title="Cover",
        sections=[{"heading": "Content 1", "text": "Body 1"}, {"heading": "Content 2", "text": "Body 2"}],
        provenance=prov,
    )
    p_m4 = _unzip(b_m4)
    # Set master bg to beige DFC7AB, slide 1 explicit brown 7B5325, slides 2 & 3 inherit master bg + saturated blue accent shape
    p_m4["ppt/slideMasters/slideMaster1.xml"] = (
        p_m4["ppt/slideMasters/slideMaster1.xml"]
        .decode()
        .replace("<p:spTree>", '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="DFC7AB"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>', 1)
        .encode()
    )
    p_m4["ppt/slides/slide1.xml"] = re.sub(
        r'<p:bg>.*?</p:bg>',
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

    # v2 Re-audit regressions & Lows:
    # 1. High (sibling placeholder leak): body idx="1" inheriting from master (18pt dark) MUST NOT inherit
    #    from sibling layout body idx="14" (white centered) or idx="20" (9pt source note) or idx="15" (60pt bold)
    from sandbox_mcp.pptx_qa import _extract_placeholder_default_style
    from sandbox_mcp.server import _sanitize_qa_report

    lay_sib = LET.fromstring(
        f'<p:sldLayout xmlns:p="{_NS_P}" xmlns:a="{_NS_A}"><p:cSld><p:spTree>'
        '<p:sp><p:nvSpPr><p:cNvPr id="10" name="BodyMain"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="11" name="SidebarDark"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="14"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="6000" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>'
        '</p:spTree></p:cSld></p:sldLayout>'.encode()
    )
    mas_sib = LET.fromstring(
        f'<p:sldMaster xmlns:p="{_NS_P}" xmlns:a="{_NS_A}"><p:cSld><p:spTree>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="MasterBody"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1800"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="MasterFtr"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" idx="3"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>'
        '</p:spTree></p:cSld></p:sldMaster>'.encode()
    )
    sz_m, b_m, algn_m, fg_m = _extract_placeholder_default_style(
        lay_sib, mas_sib, "body", "1", scale=1.0, clr_scheme={}, clr_map={}
    )
    assert (sz_m, b_m, algn_m, fg_m) == (1800, False, "l", "112233")
    # Master footer with mismatched idx ("11" on layout vs "3" on master) still resolves to 1200!
    sz_f, _, _, _ = _extract_placeholder_default_style(
        lay_sib, mas_sib, "ftr", "11", scale=1.0, clr_scheme={}, clr_map={}
    )
    assert sz_f == 1200

    # 2. Medium (M2 residual): 9-row table grown by long update_table_cell text must fail QA as out_of_bounds
    b_tbl, _ = create_pptx(
        title="T",
        sections=[{"heading": "Tbl", "table": {"columns": ["Col A", "Col B"], "rows": [[f"R{i}", "short"] for i in range(9)]}}],
        provenance=prov,
    )
    _, m_tbl_grow = mutate_pptx(
        b_tbl,
        [{"op": "update_table_cell", "slide_index": 1, "row": r, "col": 1, "text": "Long cell overflow text " * 25} for r in range(1, 9)],
        provenance=prov,
    )
    assert m_tbl_grow["qa"]["passed"] is False
    assert any(i["code"] == "out_of_bounds" and i["severity"] == "high" for i in m_tbl_grow["qa"]["issues"])

    # 3. Low #2 (XML comments + 400-digit int), Low #7 (5% alpha occlusion), Low #8 (NaN/Inf sanitizer)
    p_cmt = _unzip(b0)
    p_cmt["ppt/slideLayouts/slideLayout1.xml"] = (
        p_cmt["ppt/slideLayouts/slideLayout1.xml"].decode().replace("</p:spTree>", "<!-- layout comment --></p:spTree>").encode()
    )
    p_cmt["ppt/slides/slide2.xml"] = (
        p_cmt["ppt/slides/slide2.xml"].decode().replace("<a:p>", "<a:p><!-- para comment -->", 1).replace('lIns="91440"', f'lIns="{"9" * 400}"', 1).encode()
    )
    rcmt = render_pptx_slides(_rezip(p_cmt))
    assert len(rcmt["images"]) == 2
    assert rcmt["qa"].get("skipped") is not True

    # Low #7: 5%-alpha translucent overlay MUST NOT hide a collision with master text underneath
    p_alpha = _unzip(b0)
    p_alpha["ppt/slideMasters/slideMaster1.xml"] = p_alpha["ppt/slideMasters/slideMaster1.xml"].decode().replace(
        "</p:spTree>",
        '<p:sp><p:nvSpPr><p:cNvPr id="770" name="MasterNote"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="640000" y="6400000"/><a:ext cx="3000000" cy="300000"/></a:xfrm></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000"/><a:t>MASTER FOOTER</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>',
    ).encode()
    p_alpha["ppt/slides/slide2.xml"] = p_alpha["ppt/slides/slide2.xml"].decode().replace(
        "</p:spTree>",
        '<p:sp><p:nvSpPr><p:cNvPr id="771" name="GhostPanel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="5000"/></a:srgbClr></a:solidFill></p:spPr></p:sp></p:spTree>',
    ).encode()
    qa_alpha = audit_pptx_layout(p_alpha, slide_indices=[1])
    assert any(i["code"] == "text_overlap" and "MasterNote" in i["shape"] for i in qa_alpha["issues"])

    # Low #8: NaN / Infinity and negative slide_index safely clamped
    san = _sanitize_qa_report(
        {"score": float("nan"), "slide_count": float("inf"), "issues": [{"slide_index": -5, "severity": "high", "code": "x", "shape": "s", "detail": "d"}]}
    )
    assert san is not None and san["score"] == 100 and san["slide_count"] == 0 and san["issues"][0]["slide_index"] == 0


