from __future__ import annotations

import re

_ICON_MIN_EMU = 137_160


_ICON_MAX_EMU = 2_286_000


_MAX_HARVESTED_ICONS = 200


_DISALLOWED_ICON_LOCAL_TAGS = frozenset(
    {
        "AlternateContent",
        "graphicFrame",
        "oleObj",
        "chart",
        "videoFile",
        "audioFile",
        "wavAudioFile",
        "quickTimeFile",
        "control",
        "contentPart",
    }
)


_SCRUB_ICON_LOCAL_TAGS = frozenset(
    {
        "hlinkClick",
        "hlinkHover",
        "hlinkMouseOver",
        "custDataLst",
        "tags",
        "imgProps",
        "imgLayer",
    }
)


_ICON_SHEET_KEYWORDS = (
    "icon",
    "icons",
    "pictogram",
    "pictograms",
    "symbol",
    "symbols",
    "glyph",
    "glyphs",
    "visual library",
    "asset library",
    "brand assets",
    "graphics library",
)


_GENERIC_SHAPE_NAME_RE = re.compile(
    r"^(?:picture|image|graphic|group|shape|rectangle|oval|ellipse|line|connector|freeform|"
    r"text ?box|title|subtitle|content|placeholder|slide number|footer|date|object|chart|table|"
    r"diagram|straight connector|rounded rectangle|right arrow|left arrow|up arrow|down arrow|"
    r"callout|frame|graphicframe|isosceles triangle|isoceles triangle|parallelogram|chevron|"
    r"google shape|slide)\s*[\d#:_-]*$",
    re.IGNORECASE,
)


_TRIVIAL_PRST_GEOMS = frozenset({"rect", "roundRect", "line", "straightConnector1", "accentBorderCallout1"})


_SAFE_ICON_MEDIA_EXTS = frozenset({".svg", ".png", ".jpg", ".jpeg", ".gif"})


_ICON_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


_ICON_WS_RE = re.compile(r"[\r\n\t]+")


_ICON_STOPWORDS = frozenset(
    {
        "icon",
        "icons",
        "pictogram",
        "symbol",
        "shape",
        "graphic",
        "image",
        "picture",
        "the",
        "a",
        "an",
        "of",
        "for",
        "with",
        "and",
        "or",
        "in",
        "on",
        "to",
    }
)
