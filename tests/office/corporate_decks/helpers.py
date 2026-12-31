"""Comprehensive tests for corporate PowerPoint theming, Brand Kits, .pptx/.potx templates,
offline vector icons, logos, images, slide cloning, and security invariants."""

from __future__ import annotations

import io
import zipfile

from PIL import Image
from sandbox_mcp.office.provenance import DeliverableProvenance

_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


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
            + _ph_sp(
                3, "Subtitle 2", 'type="subTitle" idx="1"', 600_000, 3_100_000, slide_w - 1_200_000, 1_000_000
            )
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
            _ph_sp(2, "Title 1", 'type="title"')
            + _ph_sp(3, "Content Placeholder 2", 'idx="1"')
            + _ph_sp(4, "Footer 3", 'type="ftr" idx="11"', 600_000, slide_h - 450_000, 5_000_000, 300_000)
            + _ph_sp(
                5,
                "Slide Number 4",
                'type="sldNum" idx="12"',
                slide_w - 1_600_000,
                slide_h - 450_000,
                1_000_000,
                300_000,
            ),
        ),
        _layout_xml(
            "Two Content",
            "twoObj",
            _ph_sp(2, "Title 1", 'type="title"', 600_000, 260_000, slide_w - 2_400_000, 700_000)
            + _ph_sp(3, "Left Content", 'idx="1"', 600_000, 1_200_000, half_w, slide_h - 1_850_000)
            + _ph_sp(
                4,
                "Right Content",
                'idx="2"',
                600_000 + half_w + 200_000,
                1_200_000,
                half_w,
                slide_h - 1_850_000,
            ),
        ),
        _layout_xml(
            "Title Only",
            "titleOnly",
            _ph_sp(2, "Title 1", 'type="title"', 600_000, 260_000, slide_w - 2_400_000, 700_000)
            + _ph_sp(3, "Footer 2", 'type="ftr" idx="11"', 600_000, slide_h - 450_000, 5_000_000, 300_000)
            + _ph_sp(
                4,
                "Slide Number 3",
                'type="sldNum" idx="12"',
                slide_w - 1_600_000,
                slide_h - 450_000,
                1_000_000,
                300_000,
            ),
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
        overrides.append(
            '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )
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
        parts["docMetadata/LabelInfo.xml"] = (
            b'<clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata"/>'
        )
        parts["docProps/custom.xml"] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            b'<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="MSIP_Label_corp_Enabled">'
            b"<vt:lpwstr>true</vt:lpwstr></property></Properties>"
        )
        overrides.append('<Override PartName="/docMetadata/LabelInfo.xml" ContentType="application/xml"/>')
        overrides.append(
            '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
        )

    if include_macros:
        parts["ppt/vbaProject.bin"] = b"FAKEVBA"
        parts["ppt/embeddings/evil.bin"] = b"FAKEOLE"

    parts["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>' + "".join(overrides) + "</Types>"
    ).encode()

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for k in sorted(parts):
            zf.writestr(k, parts[k])
    return buf.getvalue()


def _rezip(parts: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for k in sorted(parts):
            zf.writestr(k, parts[k])
    return buf.getvalue()


def _unzip(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        return {k: zf.read(k) for k in zf.namelist()}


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
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        b'<p:spPr><a:xfrm><a:off x="500000" y="300000"/><a:ext cx="10000000" cy="600000"/></a:xfrm></p:spPr>'
        b"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Brand Icons - Operations &amp; Security</a:t></a:r></a:p></p:txBody></p:sp>"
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
        b'<p:sp><p:nvSpPr><p:cNvPr id="30" name="Freeform 9" descr="ESG sustainability leaf"/>'
        b"<p:cNvSpPr/><p:nvPr/></p:nvSpPr>"
        b'<p:spPr><a:xfrm><a:off x="4200000" y="1500000"/><a:ext cx="600000" cy="600000"/></a:xfrm>'
        b'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="24000" b="24000"/>'
        b'<a:pathLst><a:path w="24000" h="24000"><a:moveTo><a:pt x="12000" y="2000"/></a:moveTo>'
        b'<a:lnTo><a:pt x="20000" y="20000"/></a:lnTo><a:lnTo><a:pt x="4000" y="20000"/></a:lnTo><a:close/></a:path></a:pathLst>'
        b'</a:custGeom><a:solidFill><a:srgbClr val="16A34A"/></a:solidFill></p:spPr></p:sp>'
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
