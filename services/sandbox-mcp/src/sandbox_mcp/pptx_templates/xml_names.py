from __future__ import annotations

import re

from lxml import etree as LET

_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"


_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


_NS_OREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


_NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


_NS_ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"


_REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"


_REL_SLIDE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"


_REL_SLIDE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"


_REL_NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"


_REL_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"


_REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"


_REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"


_REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"


_REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


_CT_PPTX_MAIN = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


_CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"


_CT_NOTES_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"


_CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"


_TEMPLATE_MAIN_CTS = frozenset(
    {
        "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
        "application/vnd.ms-powerpoint.template.macroenabled.main+xml",
        "application/vnd.ms-powerpoint.presentation.macroenabled.main+xml",
        "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
        "application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml",
    }
)


_XML_PARSER = LET.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, recover=False)


_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


_HEX3_RE = re.compile(r"^[0-9A-Fa-f]{3}$")


MAX_IMAGE_BYTES = 5_000_000


MAX_IMAGE_PIXELS = 25_000_000


MAX_FONT_BYTES = 4_000_000
