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
    # Verify placeholder bounds inherited from Slide Master for Title and Content!
    tc_lay = next(l for l in tinfo["layouts"] if l["name"] == "Title and Content")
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
