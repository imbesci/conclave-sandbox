from __future__ import annotations

import re

from lxml import etree as LET

_FIXED_ZIP_TIME = (2026, 1, 1, 0, 0, 0)


_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


_FORMULA_INJECT_PREFIXES = ("=", "+", "-", "@")


_PLAIN_NUMBER_RE = re.compile(r"^-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$")


_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")


_XML_PARSER = LET.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, recover=False)


_AUDIT_XML_PARSER = LET.XMLParser(
    resolve_entities=False,
    no_network=True,
    dtd_validation=False,
    load_dtd=False,
    huge_tree=False,
    recover=False,
    remove_comments=True,
    remove_pis=True,
)


_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"


_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


_NS_OREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


_NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


_NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


_NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"


_NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


_NS_CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"


_NS_DC = "http://purl.org/dc/elements/1.1/"


_NS_DCTERMS = "http://purl.org/dc/terms/"


_NS_XSI = "http://www.w3.org/2001/XMLSchema-instance"


_NS_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"


_NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


_NS_XML = "http://www.w3.org/XML/1998/namespace"


_REL_CORE_PROPS = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"


_REL_CUSTOM_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"


_REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"


_REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"


_REL_SLIDE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"


_REL_SLIDE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"


_REL_NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"


_REL_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"


_REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"


_CT_CORE_PROPS = "application/vnd.openxmlformats-package.core-properties+xml"


_CT_CUSTOM_PROPS = "application/vnd.openxmlformats-officedocument.custom-properties+xml"


_CT_WORD_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"


_CT_PPTX_MAIN = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


_CT_WORD_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"


_CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"


_CT_NOTES_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"


_CT_NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"


_DANGEROUS_REL_SUFFIXES = frozenset(
    {
        "attachedtemplate",
        "oleobject",
        "package",
        "control",
        "frame",
        "subdocument",
        "externallink",
        "externallinkpath",
        "vbaproject",
        "wordvbadata",
        "activexcontrolbinary",
        "afchunk",
        "customui",
        "connections",
        "querytable",
        "xlmacrosheet",
        "xlintlmacrosheet",
        "xldialogsheet",
    }
)
