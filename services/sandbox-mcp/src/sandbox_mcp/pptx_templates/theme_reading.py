from __future__ import annotations

from lxml import etree as LET

from sandbox_mcp.pptx_templates.colors import normalize_hex
from sandbox_mcp.pptx_templates.package_paths import _CLR_SCHEME_SLOTS, _SYS_CLR_DEFAULTS, _parse_xml
from sandbox_mcp.pptx_templates.xml_names import _NS_A, _NS_P


def _parse_theme_xml(raw: bytes) -> tuple[str, dict[str, str], str, str]:
    """Parse `<a:theme>` into `(theme_name, clr_scheme, major_font, minor_font)`."""
    theme_name = "Office"
    clr_scheme: dict[str, str] = {}
    major_font = "Calibri"
    minor_font = "Calibri"
    try:
        troot = _parse_xml(raw)
        theme_name = (troot.get("name") or "Theme").strip()[:64] or "Theme"
        cs = troot.find(f"{{{_NS_A}}}themeElements/{{{_NS_A}}}clrScheme")
        if cs is not None:
            for slot in _CLR_SCHEME_SLOTS:
                el = cs.find(f"{{{_NS_A}}}{slot}")
                if el is None:
                    continue
                srgb = el.find(f"{{{_NS_A}}}srgbClr")
                if srgb is not None and (h := normalize_hex(srgb.get("val"))):
                    clr_scheme[slot] = h
                    continue
                sysc = el.find(f"{{{_NS_A}}}sysClr")
                if sysc is not None:
                    h = normalize_hex(sysc.get("lastClr")) or _SYS_CLR_DEFAULTS.get(
                        (sysc.get("val") or "").lower()
                    )
                    if h:
                        clr_scheme[slot] = h
        fs = troot.find(f"{{{_NS_A}}}themeElements/{{{_NS_A}}}fontScheme")
        if fs is not None:
            maj = fs.find(f"{{{_NS_A}}}majorFont/{{{_NS_A}}}latin")
            minf = fs.find(f"{{{_NS_A}}}minorFont/{{{_NS_A}}}latin")
            if maj is not None:
                tf = (maj.get("typeface") or "").strip()[:64]
                if tf and not tf.startswith("+"):
                    major_font = tf
            if minf is not None:
                tf = (minf.get("typeface") or "").strip()[:64]
                if tf and not tf.startswith("+"):
                    minor_font = tf
    except Exception:
        pass
    return theme_name, clr_scheme, major_font, minor_font


def _default_clr_map() -> dict[str, str]:
    return {
        "bg1": "lt1",
        "tx1": "dk1",
        "bg2": "lt2",
        "tx2": "dk2",
        "accent1": "accent1",
        "accent2": "accent2",
        "accent3": "accent3",
        "accent4": "accent4",
        "accent5": "accent5",
        "accent6": "accent6",
        "hlink": "hlink",
        "folHlink": "folHlink",
    }


def _apply_clr_map_override(base_map: dict[str, str], root: LET._Element) -> dict[str, str]:
    """Honor `<p:clrMapOvr><a:overrideClrMapping .../>` on a Slide Layout or Slide."""
    out = dict(base_map)
    ovr = root.find(f"{{{_NS_P}}}clrMapOvr/{{{_NS_A}}}overrideClrMapping")
    if ovr is not None:
        for k in list(out.keys()):
            v = ovr.get(k)
            if v:
                out[k] = v
    return out
