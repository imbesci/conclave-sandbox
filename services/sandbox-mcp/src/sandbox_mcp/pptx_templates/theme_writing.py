from __future__ import annotations

import re

from lxml import etree as LET

from sandbox_mcp.pptx_templates.colors import normalize_hex
from sandbox_mcp.pptx_templates.inspecting import inspect_pptx_template
from sandbox_mcp.pptx_templates.package_paths import _CLR_SCHEME_SLOTS, _parse_xml, _to_xml_bytes
from sandbox_mcp.pptx_templates.xml_names import _NS_A


def build_ooxml_theme_xml(
    *,
    name: str,
    dk1: str,
    lt1: str,
    dk2: str,
    lt2: str,
    accents: tuple[str, ...],
    major_font: str,
    minor_font: str,
) -> str:
    """Emit a valid OOXML `ppt/theme/theme1.xml` matching the active corporate Brand Kit or preset."""
    import html as html_mod

    def _esc(s: str) -> str:
        return html_mod.escape(re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(s)), quote=True)

    pad_acc = list(accents) + ["2563EB", "0F172A", "059669", "D97706", "7C3AED", "0891B2"]
    a1, a2, a3, a4, a5, a6 = [normalize_hex(c) or "2563EB" for c in pad_acc[:6]]
    c_dk1 = normalize_hex(dk1) or "0F172A"
    c_lt1 = normalize_hex(lt1) or "FFFFFF"
    c_dk2 = normalize_hex(dk2) or a1
    c_lt2 = normalize_hex(lt2) or "F1F5F9"
    maj = _esc(major_font or "Calibri")
    minf = _esc(minor_font or "Calibri")
    tname = _esc(name or "CorporateTheme")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<a:theme xmlns:a="{_NS_A}" name="{tname}">'
        "<a:themeElements>"
        f'<a:clrScheme name="{tname}">'
        f'<a:dk1><a:srgbClr val="{c_dk1}"/></a:dk1><a:lt1><a:srgbClr val="{c_lt1}"/></a:lt1>'
        f'<a:dk2><a:srgbClr val="{c_dk2}"/></a:dk2><a:lt2><a:srgbClr val="{c_lt2}"/></a:lt2>'
        f'<a:accent1><a:srgbClr val="{a1}"/></a:accent1><a:accent2><a:srgbClr val="{a2}"/></a:accent2>'
        f'<a:accent3><a:srgbClr val="{a3}"/></a:accent3><a:accent4><a:srgbClr val="{a4}"/></a:accent4>'
        f'<a:accent5><a:srgbClr val="{a5}"/></a:accent5><a:accent6><a:srgbClr val="{a6}"/></a:accent6>'
        f'<a:hlink><a:srgbClr val="{a1}"/></a:hlink><a:folHlink><a:srgbClr val="{c_dk2}"/></a:folHlink>'
        "</a:clrScheme>"
        f'<a:fontScheme name="{tname}">'
        f'<a:majorFont><a:latin typeface="{maj}"/><a:ea typeface=""/><a:cs typeface="{maj}"/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="{minf}"/><a:ea typeface=""/><a:cs typeface="{minf}"/></a:minorFont>'
        "</a:fontScheme>"
        '<a:fmtScheme name="Corporate">'
        '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
        "</a:fmtScheme>"
        "</a:themeElements>"
        "</a:theme>"
    )


def update_pptx_theme_part(
    parts: dict[str, bytes],
    *,
    colors: dict[str, str] | None = None,
    heading_font: str | None = None,
    body_font: str | None = None,
    theme_name: str | None = None,
) -> str:
    """Update `<a:clrScheme>` and `<a:fontScheme>` in the deck's primary `ppt/theme/theme*.xml`."""
    cat = inspect_pptx_template(parts)
    tpart = cat.theme_part or "ppt/theme/theme1.xml"
    if tpart not in parts:
        raise ValueError("presentation has no theme XML part to update")
    root = _parse_xml(parts[tpart])
    if theme_name:
        root.set(
            "name", re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(theme_name)).strip()[:64] or "Theme"
        )
    te = root.find(f"{{{_NS_A}}}themeElements")
    if te is None:
        raise ValueError("malformed theme XML: missing themeElements")

    if colors:
        cs = te.find(f"{{{_NS_A}}}clrScheme")
        if cs is not None:
            alias_map = {
                "primary": "dk2",
                "accent": "accent1",
                "background": "lt1",
                "bg": "lt1",
                "text": "dk1",
            }
            for raw_k, raw_v in colors.items():
                slot = alias_map.get(raw_k.strip().lower(), raw_k.strip())
                if slot not in _CLR_SCHEME_SLOTS:
                    continue
                hx = normalize_hex(raw_v)
                if not hx:
                    continue
                slot_el = cs.find(f"{{{_NS_A}}}{slot}")
                if slot_el is None:
                    slot_el = LET.SubElement(cs, f"{{{_NS_A}}}{slot}")
                for ch in list(slot_el):
                    slot_el.remove(ch)
                LET.SubElement(slot_el, f"{{{_NS_A}}}srgbClr", {"val": hx})

    if heading_font or body_font:
        fs = te.find(f"{{{_NS_A}}}fontScheme")
        if fs is not None:
            if heading_font:
                hf = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(heading_font)).strip()[:64]
                if hf:
                    mf = fs.find(f"{{{_NS_A}}}majorFont")
                    if mf is not None:
                        lat = mf.find(f"{{{_NS_A}}}latin")
                        if lat is None:
                            lat = LET.SubElement(mf, f"{{{_NS_A}}}latin")
                        lat.set("typeface", hf)
            if body_font:
                bf = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(body_font)).strip()[:64]
                if bf:
                    mnf = fs.find(f"{{{_NS_A}}}minorFont")
                    if mnf is not None:
                        lat = mnf.find(f"{{{_NS_A}}}latin")
                        if lat is None:
                            lat = LET.SubElement(mnf, f"{{{_NS_A}}}latin")
                        lat.set("typeface", bf)

    parts[tpart] = _to_xml_bytes(root)
    return tpart
