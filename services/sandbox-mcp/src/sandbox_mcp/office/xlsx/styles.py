from __future__ import annotations

from typing import Any


def _normalize_duke_style(style: dict[str, Any]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if "font" in style and isinstance(style["font"], dict):
        font = dict(style["font"])
        if isinstance(font.get("color"), str):
            c = font["color"]
            font["color"] = {"hex": c if c.startswith("#") else f"#{c}"}
        out["font"] = font
    if "fill" in style:
        raw_fill = style["fill"]
        if raw_fill is None or (
            isinstance(raw_fill, str) and raw_fill.strip().lower() in ("none", "clear", "")
        ):
            out["fill"] = {"fill_type": "none"}
        elif isinstance(raw_fill, dict):
            fill = dict(raw_fill)
            if isinstance(fill.get("color"), str):
                c = fill["color"]
                fill["color"] = {"hex": c if c.startswith("#") else f"#{c}"}
            if "fill_type" not in fill and "color" in fill:
                fill["fill_type"] = "solid"
            out["fill"] = fill
    if "border" in style and isinstance(style["border"], dict):
        border = {}
        for side, spec in style["border"].items():
            if isinstance(spec, dict):
                s = dict(spec)
                if isinstance(s.get("color"), str):
                    c = s["color"]
                    s["color"] = {"hex": c if c.startswith("#") else f"#{c}"}
                border[side] = s
        out["border"] = border
    if "alignment" in style and isinstance(style["alignment"], dict):
        out["alignment"] = dict(style["alignment"])
    if "number_format" in style:
        nf = style["number_format"]
        if isinstance(nf, str):
            out["number_format"] = {"format_type": "custom", "format_string": nf}
        elif isinstance(nf, dict):
            nfd = dict(nf)
            if "code" in nfd and "format_string" not in nfd:
                nfd["format_string"] = nfd.pop("code")
            if "format_type" not in nfd and "format_string" in nfd:
                nfd["format_type"] = "custom"
            out["number_format"] = nfd
    return out


_STYLE_TITLE = _normalize_duke_style(
    {"font": {"bold": True, "size": 14, "color": "#FFFFFF", "name": "Calibri"}, "fill": {"color": "#1E3F9E"}}
)


_STYLE_HEADER = _normalize_duke_style(
    {"font": {"bold": True, "size": 11, "color": "#FFFFFF", "name": "Calibri"}, "fill": {"color": "#1E3F9E"}}
)


_STYLE_SUBHEADER = _normalize_duke_style(
    {
        "font": {"bold": True, "size": 11, "color": "#1E3F9E", "name": "Calibri"},
        "fill": {"color": "#E8EEF9"},
        "border": {
            "top": {"style": "thin", "color": "#1E3F9E"},
            "bottom": {"style": "double", "color": "#1E3F9E"},
        },
    }
)


_STYLE_TOTAL_NUM = _normalize_duke_style(
    {
        "font": {"bold": True, "size": 11, "color": "#1E3F9E", "name": "Calibri"},
        "fill": {"color": "#E8EEF9"},
        "border": {
            "top": {"style": "thin", "color": "#1E3F9E"},
            "bottom": {"style": "double", "color": "#1E3F9E"},
        },
        "number_format": "#,##0.00",
    }
)


_STYLE_TOTAL_PCT = _normalize_duke_style(
    {
        "font": {"bold": True, "size": 11, "color": "#1E3F9E", "name": "Calibri"},
        "fill": {"color": "#E8EEF9"},
        "border": {
            "top": {"style": "thin", "color": "#1E3F9E"},
            "bottom": {"style": "double", "color": "#1E3F9E"},
        },
        "number_format": "0.0%",
    }
)


_STYLE_NUM = _normalize_duke_style({"font": {"size": 11, "name": "Calibri"}, "number_format": "#,##0.00"})


_STYLE_PCT = _normalize_duke_style({"font": {"size": 11, "name": "Calibri"}, "number_format": "0.0%"})


_STYLE_MUTED = _normalize_duke_style(
    {"font": {"italic": True, "size": 9, "color": "#5A6475", "name": "Calibri"}}
)
