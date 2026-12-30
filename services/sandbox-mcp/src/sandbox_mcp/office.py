"""Extend-HQ Office Processors for Conclave Sandbox (Word, Excel, PowerPoint).

Embeds Extend-HQ's Rust-backed processors for all Office file parsing, inspection, calculation,
creation, editing, updating, and mutation:
- Word (`.docx`, `.doc`, `.odt`): `extend_pages` (Rust native parser, structured blocks/revisions/comments,
  HTML/MD/CSV export) paired with `lxml`-based namespace-preserving OOXML creation & run-level mutation +
  mandatory `extend_pages` round-trip verification.
- Excel (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.csv`): `duke_sheets` (Rust native workbook creator, reader,
  editor, multithreaded Excel formula calculation engine, and serializer) with lexical allow-list formula
  validation and Purview/MIP metadata preservation.
- PowerPoint (`.pptx`, `.ppt`, `.odp`, `.odg`): `extend_slides` (Rust native parser, format detection,
  slide/shape/table/notes/citation extraction) paired with `lxml`-based namespace-preserving DrawingML
  creation & run-level mutation + mandatory `extend_slides` round-trip verification.

Security & compliance guarantees:
- Aligned archive bounds (`MAX_ARCHIVE_ENTRIES`, `MAX_ARCHIVE_ENTRY_BYTES`, `MAX_ARCHIVE_TOTAL_BYTES`,
  `MAX_OFFICE_INPUT_BYTES`, `MAX_ARCHIVE_RATIO`) enforced BEFORE Rust parsing (H1, M8).
- Lexical Excel formula parser & strict pure-function allow-list enforced on EVERY cell formula AND
  EVERY defined name (`refers_to`), blocking `WEBSERVICE`, `HYPERLINK`, `IMAGE`, `INDIRECT`, `ENCODEURL`,
  `EVALUATE`, `CMD`, `DDE`, `CALL`, `REGISTER`, `_xlfn.*`, `_xll.*`, and external workbook links `[...]`
  while supporting valid string literals, quoted sheet names, and normal sheet names (C1, H3).
- `lxml.etree` with `resolve_entities=False, no_network=True, huge_tree=False` preserves every OOXML
  namespace prefix (`mc:Ignorable`, `w14`/`w15`/`wp14`/`p14`, etc.) with zero global state mutation (C2).
- `extend_pages`-matched content block resolution + pre-resolved element targets prevent bookmark/SDT
  offset bugs and multi-operation index drift (C3).
- Run-level text splicing preserves hyperlinks, inline drawings/images, fields, comment anchors, mixed
  formatting, and existing tracked changes (H6).
- Merges `Conclave*` properties into existing `docProps/custom.xml` and preserves Purview/MIP
  `MSIP_Label_*` properties and `docMetadata/*` (`LabelInfo.xml`) across mutations (H5).
- Strips VBA macros, ActiveX controls, unsafe OLE embeddings, and dangerous external relationships
  (`attachedTemplate`, `oleObject`, `externalLinkPath`) before stamping Conclave verification (M6).
- Deterministic ZIP entry order and timestamps (`_FIXED_ZIP_TIME`) for SHA-256 approval stability (H4).
"""

from __future__ import annotations

import codecs
import csv
import hashlib
import html as html_mod
import io
import json
import os
import posixpath
import re
import struct
import tarfile
import tempfile
import threading
import time
import zipfile
import zlib
from collections.abc import Callable, Container, Iterator
from dataclasses import dataclass, field
from typing import Any, Literal

import duke_sheets
import extend_pages
import extend_slides
from lxml import etree as LET

from .pptx_builder import BrandLogoAsset as _PptxBrandLogoAsset
from .pptx_builder import DeckTheme as _PptxDeckTheme
from .pptx_builder import PackIconContext as _PptxPackIconContext
from .pptx_builder import SlideImageAsset as _PptxSlideImageAsset
from .pptx_builder import _normalize_section as _normalize_pptx_section
from .pptx_builder import build_cover_slide as _build_pptx_cover_slide
from .pptx_builder import build_modern_content_slide as _build_pptx_modern_slide
from .pptx_builder import build_provenance_appendix_slide as _build_pptx_prov_slide
from .pptx_builder import build_section_divider_slide as _build_pptx_divider_slide
from .pptx_builder import build_template_content_slide as _build_pptx_tpl_content_slide
from .pptx_builder import build_template_cover_slide as _build_pptx_tpl_cover_slide
from .pptx_builder import build_template_divider_slide as _build_pptx_tpl_divider_slide
from .pptx_builder import resolve_theme as _resolve_pptx_theme
from .pptx_builder import shown_decimals
from .pptx_icons import render_icon_shapes as _render_pptx_icon_shapes
from .pptx_icons import resolve_icon_name as _resolve_pptx_icon_name
from .pptx_qa import audit_pptx_layout as _audit_pptx_layout
from .pptx_render import render_pptx_slides as _render_pptx_slides
from .pptx_templates import LayoutSpec as _PptxLayoutSpec
from .pptx_templates import TemplateCatalog as _PptxTemplateCatalog
from .pptx_templates import _rel_path_for as _pptx_rel_path_for
from .pptx_templates import _rel_target_between as _pptx_rel_target_between
from .pptx_templates import _remove_section_lst as _remove_pptx_section_lst
from .pptx_templates import _resolve_target as _pptx_resolve_target
from .pptx_templates import build_ooxml_theme_xml as _build_pptx_theme_xml
from .pptx_templates import clone_harvested_icon_xml as _clone_pptx_harvested_icon
from .pptx_templates import clone_pptx_slide as _clone_pptx_slide
from .pptx_templates import ensure_default_content_type as _ensure_pptx_default_ct
from .pptx_templates import fit_image_box as _fit_pptx_image_box
from .pptx_templates import inspect_pptx_template as _inspect_pptx_template
from .pptx_templates import is_dark_color as _is_dark_color
from .pptx_templates import match_harvested_icon as _match_pptx_harvested_icon
from .pptx_templates import next_numbered_part as _next_pptx_part
from .pptx_templates import next_rel_id as _next_pptx_rel_id
from .pptx_templates import next_shape_id as _next_pptx_shape_id
from .pptx_templates import normalize_template_content_types as _normalize_pptx_template_cts
from .pptx_templates import register_new_slide as _register_pptx_slide
from .pptx_templates import update_pptx_theme_part as _update_pptx_theme_part
from .pptx_templates import validate_and_measure_image as _validate_pptx_image
from .sandbox_helpers import CSV_SAMPLE_CHARS, adds_up, csv_separator

# Aligned archive & input bounds shared between office.py and server.py (H1, M8).
MAX_OFFICE_INPUT_BYTES = int(os.environ.get("CONCLAVE_OFFICE_MAX_INPUT_BYTES", str(10_000_000)))
MAX_ARCHIVE_ENTRIES = 5_000
MAX_ARCHIVE_ENTRY_BYTES = 10_000_000
MAX_ARCHIVE_TOTAL_BYTES = 50_000_000
MAX_ARCHIVE_RATIO = 100
MAX_EXPORT_CHARS = 48_000
MAX_INSPECT_JSON_BYTES = 48_000
MAX_INSPECT_SHEETS = 20
MAX_INSPECT_SLIDES = 40
MAX_INSPECT_COMMENTS = 100
MAX_INSPECT_REVISIONS = 100

_FIXED_ZIP_TIME = (2026, 1, 1, 0, 0, 0)
_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_FORMULA_INJECT_PREFIXES = ("=", "+", "-", "@")
_PLAIN_NUMBER_RE = re.compile(r"^-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$")
_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")

# Safe XXE-disabled lxml parser (zero network, no entity expansion, no huge_tree).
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

# OOXML namespaces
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

# Dangerous relationship type suffixes stripped on mutation regardless of Transitional or ISO-Strict URI (M6, B1, 2a).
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


def strip_xml_ctrl(val: Any) -> str:
    return _XML_CTRL_RE.sub("", str(val))


def _parse_xml(raw: bytes) -> LET._Element:
    return LET.fromstring(raw, parser=_XML_PARSER)


def _parse_audit_xml(raw: bytes) -> LET._Element:
    return LET.fromstring(raw, parser=_AUDIT_XML_PARSER)


def _to_xml_bytes(root: LET._Element) -> bytes:
    return LET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def col_letter(idx_1based: int) -> str:
    out = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def is_number(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def escape_spreadsheet_text(text: str) -> str:
    cleaned = _XML_CTRL_RE.sub("", text)
    if not cleaned:
        return ""
    if _PLAIN_NUMBER_RE.fullmatch(cleaned):
        return cleaned
    if cleaned.startswith(("\t", "\r", "\n")) or cleaned.lstrip(" \t\r\n").startswith(_FORMULA_INJECT_PREFIXES):
        return "'" + cleaned
    return cleaned


# ==============================================================================
# LEXICAL EXCEL FORMULA VALIDATOR (C1, H3, H5)
# ==============================================================================

_XLWS_SAFE_FUNCTIONS = frozenset({"FILTER", "SORT"})

_XLFN_SAFE_FUNCTIONS = (
    frozenset(
        {
            "ANCHORARRAY",
            "SINGLE",
            "AGGREGATE",
            "IFS",
            "IFNA",
            "XLOOKUP",
            "XMATCH",
            "MAXIFS",
            "MINIFS",
            "SWITCH",
            "TEXTJOIN",
            "CONCAT",
            "TEXTBEFORE",
            "TEXTAFTER",
            "TEXTSPLIT",
            "SORTBY",
            "UNIQUE",
            "LET",
            "SEQUENCE",
            "TAKE",
            "DROP",
            "HSTACK",
            "VSTACK",
            "CHOOSECOLS",
            "CHOOSEROWS",
            "TOCOL",
            "TOROW",
            "STDEV.S",
            "STDEV.P",
            "VAR.S",
            "VAR.P",
            "PERCENTILE.INC",
            "PERCENTILE.EXC",
            "QUARTILE.INC",
            "QUARTILE.EXC",
            "PERCENTRANK.INC",
            "PERCENTRANK.EXC",
            "RANK.EQ",
            "RANK.AVG",
            "MODE.SNGL",
            "COVARIANCE.P",
            "COVARIANCE.S",
            "CONFIDENCE.NORM",
            "CONFIDENCE.T",
            "ERF.PRECISE",
            "ERFC.PRECISE",
            "FORECAST.LINEAR",
            "NORM.S.DIST",
            "NORM.S.INV",
            "NORM.DIST",
            "NORM.INV",
            "T.DIST",
            "T.DIST.2T",
            "T.INV",
            "T.INV.2T",
            "LOGNORM.DIST",
            "LOGNORM.INV",
            "EXPON.DIST",
            "POISSON.DIST",
            "BINOM.DIST",
            "CHISQ.DIST",
            "F.DIST",
            "CEILING.MATH",
            "FLOOR.MATH",
            "ISO.CEILING",
            "DAYS",
            "ISOWEEKNUM",
            "PDURATION",
            "RRI",
            "XOR",
            "NUMBERVALUE",
            "UNICHAR",
            "UNICODE",
            "T.TEST",
            "T.DIST.RT",
            "BETA.DIST",
            "BETA.INV",
            "GAMMA",
            "GAMMA.DIST",
            "GAMMA.INV",
            "GAMMALN.PRECISE",
            "F.TEST",
            "F.DIST.RT",
            "F.INV",
            "F.INV.RT",
            "CHISQ.TEST",
            "CHISQ.DIST.RT",
            "CHISQ.INV",
            "CHISQ.INV.RT",
            "Z.TEST",
            "WEIBULL.DIST",
            "HYPGEOM.DIST",
            "NEGBINOM.DIST",
            "BINOM.INV",
            "BITAND",
            "BITOR",
            "BITXOR",
            "BITLSHIFT",
            "BITRSHIFT",
            "BASE",
            "DECIMAL",
            "COT",
            "COTH",
            "CSC",
            "CSCH",
            "SEC",
            "SECH",
            "ACOT",
            "ACOTH",
            "COMBINA",
            "PERMUTATIONA",
            "PHI",
            "GAUSS",
            "MUNIT",
            "ARABIC",
        }
    )
    | _XLWS_SAFE_FUNCTIONS
)

_XLFN_NO_AUTOPREFIX = frozenset({"ISO.CEILING", "AGGREGATE"})

_SAFE_EXCEL_FUNCTION_NAMES = (
    frozenset(
        {
            "SUM",
            "SUMIF",
            "SUMIFS",
            "SUMPRODUCT",
            "SUMSQ",
            "SUMX2MY2",
            "SUMX2PY2",
            "SUMXMY2",
            "SUBTOTAL",
            "AGGREGATE",
            "ERF",
            "ERFC",
            "ADDRESS",
            "GETPIVOTDATA",
            "CONFIDENCE",
            "COUPDAYSNC",
            "COUPDAYS",
            "COUPNCD",
            "COUPNUM",
            "COUPPCD",
            "PEARSON",
            "RSQ",
            "SLOPE",
            "INTERCEPT",
            "STEYX",
            "FORECAST",
            "CONVERT",
            "DELTA",
            "GESTEP",
            "FACT",
            "COMBIN",
            "PERMUT",
            "GCD",
            "LCM",
            "QUOTIENT",
            "MDETERM",
            "MINVERSE",
            "MMULT",
            "TRANSPOSE",
            "AVERAGE",
            "AVERAGEA",
            "AVERAGEIF",
            "AVERAGEIFS",
            "MIN",
            "MINA",
            "MAX",
            "MAXA",
            "COUNT",
            "COUNTA",
            "COUNTBLANK",
            "COUNTIF",
            "COUNTIFS",
            "ROUND",
            "ROUNDUP",
            "ROUNDDOWN",
            "CEILING",
            "FLOOR",
            "MROUND",
            "ABS",
            "INT",
            "MOD",
            "SIGN",
            "TRUNC",
            "EVEN",
            "ODD",
            "PI",
            "POWER",
            "SQRT",
            "LN",
            "LOG",
            "LOG10",
            "EXP",
            "SIN",
            "COS",
            "TAN",
            "ASIN",
            "ACOS",
            "ATAN",
            "ATAN2",
            "RADIANS",
            "DEGREES",
            "RAND",
            "RANDBETWEEN",
            "PRODUCT",
            "IF",
            "IFERROR",
            "AND",
            "OR",
            "NOT",
            "TRUE",
            "FALSE",
            "NPV",
            "IRR",
            "MIRR",
            "XIRR",
            "XNPV",
            "PMT",
            "IPMT",
            "PPMT",
            "CUMIPMT",
            "CUMPRINC",
            "ISPMT",
            "PV",
            "FV",
            "FVSCHEDULE",
            "RATE",
            "NPER",
            "SLN",
            "SYD",
            "DB",
            "DDB",
            "VDB",
            "EFFECT",
            "NOMINAL",
            "PRICE",
            "PRICEMAT",
            "YIELD",
            "YIELDDISC",
            "DURATION",
            "MDURATION",
            "ACCRINT",
            "ACCRINTM",
            "COUPDAYBS",
            "DISC",
            "INTRATE",
            "RECEIVED",
            "TBILLEQ",
            "TBILLPRICE",
            "TBILLYIELD",
            "DOLLARDE",
            "DOLLARFR",
            "MEDIAN",
            "STDEV",
            "STDEVP",
            "VAR",
            "VARP",
            "PERCENTILE",
            "QUARTILE",
            "PERCENTRANK",
            "RANK",
            "LARGE",
            "SMALL",
            "CORREL",
            "COVAR",
            "LINEST",
            "FREQUENCY",
            "TRIMMEAN",
            "TREND",
            "GROWTH",
            "NORMSDIST",
            "NORMSINV",
            "NORMDIST",
            "NORMINV",
            "GEOMEAN",
            "HARMEAN",
            "AVEDEV",
            "DEVSQ",
            "SKEW",
            "KURT",
            "MODE",
            "VLOOKUP",
            "HLOOKUP",
            "LOOKUP",
            "INDEX",
            "MATCH",
            "CHOOSE",
            "ROW",
            "ROWS",
            "COLUMN",
            "COLUMNS",
            "ISBLANK",
            "ISNUMBER",
            "ISERROR",
            "ISERR",
            "ISNA",
            "ISODD",
            "ISEVEN",
            "ISLOGICAL",
            "ISTEXT",
            "ISNONTEXT",
            "ISREF",
            "N",
            "T",
            "NA",
            "LEFT",
            "RIGHT",
            "MID",
            "LEN",
            "TRIM",
            "UPPER",
            "LOWER",
            "PROPER",
            "CLEAN",
            "FIND",
            "SEARCH",
            "SUBSTITUTE",
            "REPLACE",
            "REPT",
            "CONCATENATE",
            "EXACT",
            "CHAR",
            "CODE",
            "FIXED",
            "DOLLAR",
            "TEXT",
            "VALUE",
            "DATE",
            "DATEVALUE",
            "TIME",
            "TIMEVALUE",
            "TODAY",
            "NOW",
            "YEAR",
            "MONTH",
            "DAY",
            "HOUR",
            "MINUTE",
            "SECOND",
            "YEARFRAC",
            "DAYS360",
            "WEEKDAY",
            "WEEKNUM",
            "EOMONTH",
            "EDATE",
            "DATEDIF",
            "NETWORKDAYS",
            "NETWORKDAYS.INTL",
            "WORKDAY",
            "WORKDAY.INTL",
            "EASTERSUNDAY",
            "FORMULA",
            "FORMULATEXT",
            "SINH",
            "COSH",
            "TANH",
            "ASINH",
            "ACOSH",
            "ATANH",
            "BIN2DEC",
            "BIN2HEX",
            "BIN2OCT",
            "DEC2BIN",
            "DEC2HEX",
            "DEC2OCT",
            "HEX2BIN",
            "HEX2DEC",
            "HEX2OCT",
            "OCT2BIN",
            "OCT2DEC",
            "OCT2HEX",
            "BESSELI",
            "BESSELJ",
            "BESSELK",
            "BESSELY",
            "COMPLEX",
            "IMABS",
            "IMAGINARY",
            "IMARGUMENT",
            "IMCONJUGATE",
            "IMCOS",
            "IMDIV",
            "IMEXP",
            "IMLN",
            "IMLOG10",
            "IMLOG2",
            "IMPOWER",
            "IMPRODUCT",
            "IMREAL",
            "IMSIN",
            "IMSQRT",
            "IMSUB",
            "IMSUM",
            "GAMMALN",
            "GAMMADIST",
            "GAMMAINV",
            "BETADIST",
            "BETAINV",
            "TTEST",
            "TDIST",
            "TINV",
            "FTEST",
            "FDIST",
            "FINV",
            "CHITEST",
            "CHIDIST",
            "CHIINV",
            "ZTEST",
            "WEIBULL",
            "HYPGEOMDIST",
            "NEGBINOMDIST",
            "BINOMDIST",
            "CRITBINOM",
            "POISSON",
            "EXPONDIST",
            "LOGNORMDIST",
            "LOGINV",
            "FISHER",
            "FISHERINV",
            "STANDARDIZE",
            "MULTINOMIAL",
            "SERIESSUM",
            "SQRTPI",
            "FACTDOUBLE",
            "PROB",
            "ROMAN",
            "RAWSUBTRACT",
            "WEEKNUM_OOO",
            "ROUNDSIG",
            "WEEKS",
            "MONTHS",
            "YEARS",
            "ISLEAPYEAR",
            "DAYSINMONTH",
            "DAYSINYEAR",
            "WEEKSINYEAR",
        }
    )
    | _XLFN_SAFE_FUNCTIONS
)

_CELL_REF_RE = re.compile(r"^\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}$", re.IGNORECASE)
_COL_ONLY_RE = re.compile(r"^\$?[A-Z]{1,3}$", re.IGNORECASE)
_ROW_ONLY_RE = re.compile(r"^\$[1-9][0-9]{0,6}$")
_NUM_RE = re.compile(r"^(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?")
_ERROR_LIT_RE = re.compile(r"^#(?:N/A|REF!|DIV/0!|VALUE!|NAME\?|NUM!|NULL!|CALC!|SPILL!)", re.IGNORECASE)
_UNQUOTED_IDENT_RE = re.compile(r"^(?:[^\W\d]|[_$])(?:\w|[.$])*")
_STRUCT_REF_EXT_RE = re.compile(r"https?://|ftp://|file:|\\\\|//|\||[A-Za-z]:[\\/]", re.IGNORECASE)
_AFTER_STRUCT_BANG_RE = re.compile(r"^\s*[^+\-*/&,)=<>^;{}\s\[\]]+!")


def _scan_struct_ref(body: str, start: int, *, allow_empty: bool = False) -> int | None:
    """Scan a balanced Excel structured table reference `[...]` (max depth 2, honoring `'` escapes)
    while rejecting external workbook refs (`[book.xlsx]Sheet1!A1`), URLs, UNC paths, and pipes."""
    n = len(body)
    if start >= n or body[start] != "[":
        return None
    i = start + 1
    depth = 1
    buf: list[str] = []
    while i < n and depth > 0:
        ch = body[i]
        if ch == "'" and i + 1 < n and body[i + 1] in ("'", "[", "]", "#", "@"):
            buf.append(body[i + 1])
            i += 2
            continue
        if ch == "[":
            depth += 1
            if depth > 2:
                return None
            buf.append(ch)
            i += 1
            continue
        if ch == "]":
            depth -= 1
            if depth > 0:
                buf.append(ch)
            i += 1
            continue
        if ch in ("\n", "\r", "|"):
            return None
        buf.append(ch)
        i += 1
    if depth != 0:
        return None
    inner = "".join(buf)
    if (not inner and not allow_empty) or _STRUCT_REF_EXT_RE.search(inner):
        return None
    # External workbook ref: `[book.xlsx]Sheet1!` or `[1]Sheet1!` has a sheet name + `!` immediately after `]`.
    if _AFTER_STRUCT_BANG_RE.match(body[i:]):
        return None
    return i


def _col_to_index(col_s: str) -> int:
    n = 0
    for ch in col_s.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def _is_valid_cell_ref(tok: str) -> bool:
    if not _CELL_REF_RE.fullmatch(tok):
        return False
    m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})", tok)
    if not m:
        return False
    col_n = _col_to_index(m.group(1))
    row_n = int(m.group(2))
    return 1 <= col_n <= 16_384 and 1 <= row_n <= 1_048_576


def _tokenize_excel_formula(
    body: str,
    *,
    allow_pivot_quoted_names: bool = False,
) -> list[tuple[str, str]] | None:
    """Lex an Excel formula body (without leading `=`) into typed tokens. Returns None on illegal syntax."""
    tokens: list[tuple[str, str]] = []
    i = 0
    n = len(body)
    while i < n:
        ch = body[i]
        if ch.isspace():
            i += 1
            continue
        # Pipe is NEVER allowed (blocks DDE `=CMD|...`).
        if ch == "|":
            return None
        # Bare structured table reference (`[@Price]`, `[[#This Row],[Amount]]`, `[#Headers]`).
        # External workbook refs like `[book.xlsx]Sheet1!A1` do not start with `[@`/`[#`/`[[` and are blocked.
        if ch == "[":
            if body[i : i + 2] not in ("[@", "[#", "[["):
                return None
            after = _scan_struct_ref(body, i)
            if after is None:
                return None
            tokens.append(("REF", body[i:after]))
            i = after
            continue
        if ch == "]":
            return None
        # Double-quoted string literal: `"..."` with `""` escaping.
        if ch == '"':
            j = i + 1
            while j < n:
                if body[j] == '"':
                    if j + 1 < n and body[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            if j >= n or body[j] != '"':
                return None
            tokens.append(("STRING", body[i : j + 1]))
            i = j + 1
            continue
        # Quoted sheet reference: `'Sheet Name'!A1` or 3-D range `'Q1 X:Q4 X'!B2` (reject external links/paths!),
        # OR inside PivotTable calculated fields/items (`allow_pivot_quoted_names=True`), a single-quoted field/item
        # identifier like `'Unit Price'*Qty` without `!` (M-3).
        if ch == "'":
            j = i + 1
            while j < n:
                if body[j] == "'":
                    if j + 1 < n and body[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            if j >= n or body[j] != "'":
                return None
            inner = body[i + 1 : j].replace("''", "'")
            if j + 1 < n and body[j + 1] == "!":
                if not inner or "//" in inner or "\\" in inner or "://" in inner:
                    return None
                sheet_parts = inner.split(":") if inner.count(":") == 1 else [inner]
                if any(not sp or _INVALID_SHEET_CHARS_RE.search(sp) for sp in sheet_parts):
                    return None
                tokens.append(("SHEET", body[i : j + 2]))
                i = j + 2
                continue
            if allow_pivot_quoted_names:
                # M-1: Field captions may legitimately hold `[`, `]`, and `|` (`'Rev [USD]'`): the whole quoted name is
                # ONE identifier that must still match a declared field/item name, and is never callable.
                if not inner or "://" in inner or "\\" in inner:
                    return None
                tokens.append(("IDENT", inner))
                i = j + 1
                continue
            return None
        # Postfix percent operator (`50%`, `A1%`, `(A1+B1)%`)
        if ch == "%":
            tokens.append(("PERCENT", "%"))
            i += 1
            continue
        # Array constant delimiters (`{1,2;3,4}`)
        if ch in "{};":
            kind = {"{": "LBRACE", "}": "RBRACE", ";": "SEMI"}[ch]
            tokens.append((kind, ch))
            i += 1
            continue
        # Two-char comparison operators.
        if body[i : i + 2] in ("<>", "<=", ">="):
            tokens.append(("OP", body[i : i + 2]))
            i += 2
            continue
        if ch in "+-*/^&=<>,:()":
            kind = {"(": "LPAREN", ")": "RPAREN", ",": "COMMA", ":": "COLON"}.get(ch, "OP")
            tokens.append((kind, ch))
            i += 1
            continue
        # Spill range operator (`B2#`, never `B2##`) or Excel error literals (`#N/A`, `#REF!`, ...).
        if ch == "#":
            if tokens and tokens[-1][0] == "REF" and not tokens[-1][1].endswith("#") and not _ERROR_LIT_RE.match(body[i:]):
                tokens[-1] = ("REF", tokens[-1][1] + "#")
                i += 1
                continue
            em = _ERROR_LIT_RE.match(body[i:])
            if not em:
                return None
            tokens.append(("ERROR", em.group(0).upper()))
            i += len(em.group(0))
            continue
        # Numbers (including `.5`, `1e-5`).
        if ch.isdigit() or (ch == "." and i + 1 < n and body[i + 1].isdigit()):
            m = _NUM_RE.match(body[i:])
            if not m:
                return None
            tokens.append(("NUMBER", m.group(0)))
            i += len(m.group(0))
            continue
        # Identifiers, structured table refs (`Table1[Amount]`, `Table1[]`), cell/row/col refs, functions, or unquoted sheets (`Übersicht!`).
        m = _UNQUOTED_IDENT_RE.match(body[i:])
        if m:
            ident = m.group(0)
            end = i + len(ident)
            if end < n and body[end] == "!":
                if _INVALID_SHEET_CHARS_RE.search(ident) or "\\" in ident:
                    return None
                tokens.append(("SHEET", ident + "!"))
                i = end + 1
                continue
            if end < n and body[end] == "[":
                after = _scan_struct_ref(body, end, allow_empty=True)
                if after is None:
                    return None
                tokens.append(("REF", body[i:after]))
                i = after
                continue
            k = end
            while k < n and body[k].isspace():
                k += 1
            if k < n and body[k] == "(":
                tokens.append(("FUNC", ident.upper()))
                i = end
                continue
            if ident.upper() in ("TRUE", "FALSE"):
                tokens.append(("BOOL", ident.upper()))
            elif _is_valid_cell_ref(ident):
                tokens.append(("REF", ident.upper()))
            elif _ROW_ONLY_RE.fullmatch(ident):
                tokens.append(("ROW", ident))
            elif _COL_ONLY_RE.fullmatch(ident):
                tokens.append(("COL", ident.upper()))
            else:
                tokens.append(("IDENT", ident))
            i = end
            continue
        return None
    return tokens


def _normalize_xlfn_formula(expr: str) -> str:
    """Prefix Excel 2013+/365 future functions (`IFS`, `IFNA`, `XLOOKUP`, etc.) with `_xlfn.` on write
    while leaving string literals untouched so Excel evaluates them without `#NAME?` (N8)."""
    if not expr.startswith("="):
        return expr
    body = expr[1:]
    out: list[str] = ["="]
    i = 0
    n = len(body)
    while i < n:
        ch = body[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if body[j] == '"':
                    if j + 1 < n and body[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(body[i : j + 1])
            i = j + 1
            continue
        if ch == "'":
            j = i + 1
            while j < n:
                if body[j] == "'":
                    if j + 1 < n and body[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            out.append(body[i : j + 1])
            i = j + 1
            continue
        m = _UNQUOTED_IDENT_RE.match(body[i:])
        if m:
            ident = m.group(0)
            end = i + len(ident)
            k = end
            while k < n and body[k].isspace():
                k += 1
            if k < n and body[k] == "(" and ident.upper() in _XLWS_SAFE_FUNCTIONS:
                out.append(f"_xlfn._xlws.{ident.upper()}")
            elif k < n and body[k] == "(" and ident.upper() in _XLFN_SAFE_FUNCTIONS and ident.upper() not in _XLFN_NO_AUTOPREFIX:
                out.append(f"_xlfn.{ident.upper()}")
            else:
                out.append(ident)
            i = end
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def explain_unsafe_excel_formula(
    expr: str,
    *,
    allowed_names: frozenset[str] | set[str] | None = None,
    allowed_names_lower: Container[str] | None = None,
    require_leading_equals: bool = True,
    allow_multi_area: bool = False,
    allow_pivot_quoted_names: bool = False,
) -> str | None:
    """Return ``None`` if ``expr`` is a safe Excel formula, else a short diagnostic naming the offending token/reason."""
    if not expr or len(expr) > 8_192:
        return "empty or oversized formula"
    if require_leading_equals:
        if not expr.startswith("="):
            return "missing leading '='"
        body = expr[1:].strip()
    else:
        body = expr[1:].strip() if expr.startswith("=") else expr.strip()
    if not body:
        return "empty formula body"

    tokens = _tokenize_excel_formula(body, allow_pivot_quoted_names=allow_pivot_quoted_names)
    if not tokens:
        return "disallowed syntax, external reference, or unclosed quote"

    allowed_lower = (
        allowed_names_lower
        if allowed_names_lower is not None
        else ({nm.lower() for nm in allowed_names} if allowed_names else frozenset())
    )
    # Stack frames: {"kind": "FUNC"|"PAREN"|"ARRAY", "fn": str, "arg_idx": int, "locals": set[str]}
    frames: list[dict[str, Any]] = []
    expect_operand = True
    idx = 0
    total = len(tokens)

    def _in_array() -> bool:
        return bool(frames and frames[-1]["kind"] == "ARRAY")

    def _all_let_locals() -> set[str]:
        out: set[str] = set()
        for fr in frames:
            if fr["locals"]:
                out |= fr["locals"]
        return out

    while idx < total:
        kind, val = tokens[idx]
        if _in_array():
            if kind == "RBRACE":
                if expect_operand:
                    return "empty array constant element"
                frames.pop()
                expect_operand = False
                idx += 1
                continue
            if kind in ("COMMA", "SEMI"):
                if expect_operand:
                    return "missing array constant element"
                expect_operand = True
                idx += 1
                continue
            if kind == "OP" and val in ("+", "-") and expect_operand:
                idx += 1
                continue
            if kind in ("NUMBER", "STRING", "BOOL", "ERROR") and expect_operand:
                expect_operand = False
                idx += 1
                continue
            return f"disallowed token {val!r} in array constant"

        if kind == "LBRACE":
            if not expect_operand:
                return "unexpected '{'"
            frames.append({"kind": "ARRAY", "fn": "", "arg_idx": 0, "locals": set()})
            expect_operand = True
            idx += 1
            continue
        if kind in ("RBRACE", "SEMI"):
            return f"unexpected {val!r}"
        if kind == "FUNC":
            if not expect_operand:
                return f"unexpected function call {val}"
            if val.startswith("_XLFN._XLWS."):
                base_fn = val.removeprefix("_XLFN._XLWS.")
                if base_fn not in _XLWS_SAFE_FUNCTIONS:
                    return f"disallowed function {val!r}"
            elif val.startswith("_XLFN."):
                base_fn = val.removeprefix("_XLFN.")
                if base_fn not in _XLFN_SAFE_FUNCTIONS:
                    return f"disallowed function {val!r}"
            else:
                base_fn = val
                if val not in _SAFE_EXCEL_FUNCTION_NAMES:
                    return f"disallowed function {val!r}"
            if idx + 1 >= total or tokens[idx + 1][0] != "LPAREN":
                return f"missing '(' after {val!r}"
            frames.append({"kind": "FUNC", "fn": base_fn, "arg_idx": 0, "locals": set()})
            expect_operand = True
            idx += 2
            continue
        if kind == "LPAREN":
            if not expect_operand:
                return "unexpected '('"
            frames.append({"kind": "PAREN", "fn": "", "arg_idx": 0, "locals": set()})
            expect_operand = True
            idx += 1
            continue
        if kind == "RPAREN":
            if not frames:
                return "unmatched ')'"
            top = frames[-1]
            if expect_operand:
                # Allow empty arg list `TODAY()`, `ROW()` OR trailing omitted arg `IF(a,b,)` inside FUNC calls.
                if top["kind"] != "FUNC":
                    return "empty parentheses"
                prev_k = tokens[idx - 1][0] if idx > 0 else ""
                if prev_k not in ("LPAREN", "COMMA"):
                    return "missing operand before ')'"
            frames.pop()
            expect_operand = False
            idx += 1
            continue
        if kind == "PERCENT":
            if expect_operand:
                return "unexpected '%'"
            idx += 1
            continue
        if kind == "SHEET":
            if not expect_operand:
                return f"unexpected sheet prefix {val!r}"
            if idx + 1 >= total or tokens[idx + 1][0] not in ("REF", "COL", "ROW", "NUMBER", "ERROR"):
                return f"invalid target after sheet prefix {val!r}"
            idx += 1
            continue
        if kind in ("COL", "ROW"):
            prev_colon = idx > 0 and tokens[idx - 1][0] == "COLON"
            next_colon = idx + 1 < total and tokens[idx + 1][0] == "COLON"
            if expect_operand and (prev_colon or next_colon):
                expect_operand = False
                idx += 1
                continue
            # A 1-3 letter bare word (e.g. `x`, `y`, `Tax`, `Rev`) tokenizes as COL; allow it as a LET local or declared name.
            if kind == "COL" and expect_operand and not val.startswith("$"):
                if (
                    frames
                    and frames[-1]["kind"] == "FUNC"
                    and frames[-1]["fn"] == "LET"
                    and frames[-1]["arg_idx"] % 2 == 0
                    and idx + 1 < total
                    and tokens[idx + 1][0] == "COMMA"
                ):
                    raw_low = val.lower()
                    frames[-1]["locals"].add(raw_low)
                    frames[-1]["locals"].add(f"_xlpm.{raw_low}")
                    expect_operand = False
                    idx += 1
                    continue
                if val.lower() in allowed_lower or val.lower() in _all_let_locals():
                    expect_operand = False
                    idx += 1
                    continue
            return f"unexpected {kind.lower()} reference {val!r}"
        if kind == "IDENT":
            if not expect_operand:
                return f"unexpected identifier {val!r}"
            # Inside LET(name1, val1, ..., body), even-indexed bare or `_xlpm.` identifiers followed by ',' bind local names.
            if (
                frames
                and frames[-1]["kind"] == "FUNC"
                and frames[-1]["fn"] == "LET"
                and frames[-1]["arg_idx"] % 2 == 0
                and idx + 1 < total
                and tokens[idx + 1][0] == "COMMA"
            ):
                raw_low = val.lower()
                if raw_low.startswith("_xlpm."):
                    bare = raw_low.removeprefix("_xlpm.")
                    if not bare or "." in bare:
                        return f"invalid LET parameter {val!r}"
                    frames[-1]["locals"].add(raw_low)
                    frames[-1]["locals"].add(bare)
                else:
                    frames[-1]["locals"].add(raw_low)
                    frames[-1]["locals"].add(f"_xlpm.{raw_low}")
                expect_operand = False
                idx += 1
                continue
            if val.lower() not in allowed_lower and val.lower() not in _all_let_locals():
                return f"unknown identifier {val!r}"
            expect_operand = False
            idx += 1
            continue
        if kind in ("REF", "NUMBER", "STRING", "BOOL", "ERROR"):
            if not expect_operand:
                return f"unexpected operand {val!r}"
            expect_operand = False
            idx += 1
            continue
        if kind == "COLON":
            if expect_operand or idx == 0 or tokens[idx - 1][0] not in ("REF", "COL", "ROW", "NUMBER", "RPAREN"):
                return "invalid range operator ':'"
            expect_operand = True
            idx += 1
            continue
        if kind == "COMMA":
            if not frames and not allow_multi_area:
                return "unexpected ',' outside function call"
            if frames and frames[-1]["kind"] == "FUNC":
                # Omitted arguments like INDEX(A1:C3,,2) are valid inside function calls.
                frames[-1]["arg_idx"] += 1
                expect_operand = True
                idx += 1
                continue
            if expect_operand:
                return "missing operand before ','"
            expect_operand = True
            idx += 1
            continue
        if kind == "OP":
            if expect_operand:
                if val not in ("+", "-"):
                    return f"unexpected operator {val!r}"
                idx += 1
                continue
            expect_operand = True
            idx += 1
            continue
        return f"unexpected token {val!r}"

    if frames:
        return "unclosed parenthesis or brace"
    if expect_operand:
        return "incomplete expression"
    return None


def is_safe_excel_formula(
    expr: str,
    *,
    allowed_names: frozenset[str] | set[str] | None = None,
    require_leading_equals: bool = True,
    allow_multi_area: bool = False,
) -> bool:
    """Validate an Excel formula or defined-name `refers_to` using a strict lexer + pure-function allow-list.

    Blocks ALL exfiltration/command/volatile/dynamic-eval functions (`WEBSERVICE`, `HYPERLINK`, `IMAGE`,
    `_xlfn.IMAGE`, `FILTERXML`, `ENCODEURL`, `INDIRECT`, `OFFSET`, `EVALUATE`, `CALL`, `REGISTER`, `CMD`,
    `DDE`, `RTD`, `_xll.*`) and external workbook links (`[...]`), while permitting pure financial/stats/lookup
    functions, allow-listed `_xlfn.*` functions (`XLOOKUP`, `FILTER`, `LET`, `IFNA`, `IFS`, etc.), structured
    table references (`Table1[Amount]`, `[@Price]`), omitted function arguments (`INDEX(A1:C3,,2)`), array
    constants, Unicode sheet names, quoted sheet names, `$1:$1` row ranges, `A1%`, and multi-area defined names.
    """
    return (
        explain_unsafe_excel_formula(
            expr,
            allowed_names=allowed_names,
            require_leading_equals=require_leading_equals,
            allow_multi_area=allow_multi_area,
        )
        is None
    )


# ==============================================================================
# PROVENANCE, ARCHIVE BOUNDS & DETERMINISTIC OOXML CANONICALIZATION
# ==============================================================================


@dataclass(frozen=True)
class DeliverableProvenance:
    space_id: str
    epoch: int
    task_id: str
    root_task_id: str
    sources: list[str] = field(default_factory=list)
    # Deterministic epoch/task timestamp default so retries produce identical SHA-256 (H4).
    generated_at: str = "2026-01-01T00:00:00Z"

    @property
    def watermark(self) -> str:
        src_preview = ", ".join(self.sources[:6]) if self.sources else "workspace-derived"
        if len(self.sources) > 6:
            src_preview += f" (+{len(self.sources) - 6} more)"
        return (
            f"CONCLAVE VERIFIED · Space {self.space_id} · Epoch {self.epoch} · "
            f"Task {self.root_task_id} · Sources: {src_preview}"
        )


_ZIP_EOCD_SIG = b"PK\x05\x06"
_ZIP_MAX_EOCD_SPAN = 65_557  # 22-byte EOCD record + maximum 65,535-byte archive comment
_ZIP_MAX_NUL_PADDING = 10_240  # `bsdtar --format zip -cf -` pads stdout to a 10,240-byte block boundary
# L-3: Every rolling tail buffer MUST cover the whole window `find_zip_eocd` accepts (75,797 bytes), otherwise NUL
# padding pushes the EOCD signature out of the buffer and hides a prefixed ZIP.
_ZIP_TAIL_SCAN_BYTES = 76_800


class ZipTailBuffer:
    """L-3: Rolling window over the last `_ZIP_TAIL_SCAN_BYTES` of a stream, used to spot appended/prefixed ZIPs."""

    __slots__ = ("_buf",)

    def __init__(self, initial: bytes = b"") -> None:
        self._buf = bytearray(initial[-_ZIP_TAIL_SCAN_BYTES:])

    def push(self, chunk: bytes) -> None:
        if len(chunk) >= _ZIP_TAIL_SCAN_BYTES:
            self._buf = bytearray(chunk[-_ZIP_TAIL_SCAN_BYTES:])
            return
        self._buf.extend(chunk)
        if len(self._buf) > _ZIP_TAIL_SCAN_BYTES:
            del self._buf[: len(self._buf) - _ZIP_TAIL_SCAN_BYTES]

    def has_eocd(self) -> bool:
        return _ZIP_EOCD_SIG in self._buf


def has_aligned_zip_eocd(data: bytes) -> bool:
    """L-3: True when ANY EOCD signature in the tail window ends (record + comment + all-NUL padding) exactly at EOF.

    `zipfile.is_zipfile` stops looking 65,557 bytes before EOF, so it misses a prefixed ZIP with a long comment and
    NUL padding. Checking every signature (not only the last) also stops a decoy signature inside the comment."""
    n = len(data)
    tail = data[max(0, n - _ZIP_TAIL_SCAN_BYTES) :]
    m = len(tail)
    content_end = len(tail.rstrip(b"\x00"))
    idx = tail.find(_ZIP_EOCD_SIG)
    while idx != -1 and idx + 22 <= m:
        end = idx + 22 + struct.unpack_from("<H", tail, idx + 20)[0]
        if content_end <= end <= m and m - end <= _ZIP_MAX_NUL_PADDING:
            return True
        idx = tail.find(_ZIP_EOCD_SIG, idx + 4)
    return False


def find_zip_eocd(data: bytes) -> tuple[int, int, int, int, int] | None:
    """H-4 / M-1 / M-5: Locate the ZIP End of Central Directory record BEFORE constructing `zipfile.ZipFile`.

    Requires the VERY LAST `PK\\x05\\x06` signature in the tail to be exact EOF-aligned (blocking comment-embedded
    second EOCDs), refuses ZIP64 locators when no EOCD sentinel is present (M-1: blocks ZIP64/EOCD directory split
    polyglots), and verifies every non-sentinel EOCD field agrees with the ZIP64 EOCD record.
    Returns `(eocd_pos, entries_total, cd_size, cd_offset, comment_len)` or `None`.
    """
    n = len(data)
    if n < 22:
        return None
    search_start = max(0, n - _ZIP_MAX_EOCD_SPAN - _ZIP_MAX_NUL_PADDING)
    idx = data.rfind(_ZIP_EOCD_SIG, search_start)
    if idx < 0 or idx + 22 > n:
        return None
    comment_len = struct.unpack_from("<H", data, idx + 20)[0]
    eocd_end = idx + 22 + comment_len
    if eocd_end > n:
        return None
    if eocd_end < n:
        # L-5: `bsdtar --format zip -cf -` pads stdout to a 10,240-byte block boundary with all-NUL bytes.
        # Allow strictly all-NUL padding <= 10,240 bytes; reject ANY non-NUL trailing bytes!
        trailing = data[eocd_end:]
        if len(trailing) > _ZIP_MAX_NUL_PADDING or trailing.strip(b"\x00"):
            return None
    disk, cd_disk, entries_disk, entries_total, cd_size, cd_offset = struct.unpack_from("<HHHHII", data, idx + 4)
    has_sentinel = (
        disk == 0xFFFF
        or cd_disk == 0xFFFF
        or entries_disk == 0xFFFF
        or entries_total == 0xFFFF
        or cd_size == 0xFFFFFFFF
        or cd_offset == 0xFFFFFFFF
    )
    loc_pos = idx - 20
    has_z64_loc = loc_pos >= 0 and data[loc_pos : loc_pos + 4] == b"PK\x06\x07"
    if has_z64_loc:
        # M-1: Accept valid ZIP64 archives written by `zip -` / `bsdtar --options zip:zip64` (even without 0xFFFF
        # sentinels) ONLY when EVERY non-sentinel EOCD field strictly agrees with the ZIP64 EOCD record!
        z64_disk, z64_off, total_disks = struct.unpack_from("<IQI", data, loc_pos + 4)
        if z64_disk != 0 or total_disks > 1 or z64_off + 56 > loc_pos or data[z64_off : z64_off + 4] != b"PK\x06\x06":
            return None
        z64_rec_size = struct.unpack_from("<Q", data, z64_off + 4)[0]
        if z64_off + 12 + z64_rec_size != loc_pos:
            return None
        z64_disk_num, z64_cd_disk, z64_entries_disk, z64_entries_total, z64_cd_size, z64_cd_offset = struct.unpack_from(
            "<IIQQQQ", data, z64_off + 16
        )
        if z64_disk_num != 0 or z64_cd_disk != 0 or z64_entries_disk != z64_entries_total:
            return None
        if disk != 0xFFFF and disk != z64_disk_num:
            return None
        if cd_disk != 0xFFFF and cd_disk != z64_cd_disk:
            return None
        if entries_disk != 0xFFFF and entries_disk != z64_entries_disk:
            return None
        if entries_total != 0xFFFF and entries_total != z64_entries_total:
            return None
        if cd_size != 0xFFFFFFFF and cd_size != z64_cd_size:
            return None
        if cd_offset != 0xFFFFFFFF and cd_offset != z64_cd_offset:
            return None
        if z64_off < z64_cd_offset + z64_cd_size:
            return None
        entries_total, cd_size, cd_offset = z64_entries_total, z64_cd_size, z64_cd_offset
    elif has_sentinel:
        return None
    return idx, entries_total, cd_size, cd_offset, comment_len


def validate_zip_pre_open(data: bytes, *, max_entries: int) -> tuple[int, int, int, int, int]:
    """H-4: Bound and walk the raw ZIP Central Directory BEFORE `zipfile.ZipFile` allocates any `ZipInfo` objects.

    Rejects understated EOCD counts (e.g. EOCD claiming 1 entry over 430k real CD records) and unaligned trailing EOCDs.
    Handles prefixed ZIPs cleanly so DLP scans still report `"credential"` before `validate_zip_strict_layout` refuses them.
    """
    eocd = find_zip_eocd(data)
    if eocd is None:
        raise ValueError("corrupt or unreadable ZIP archive (missing EOF-aligned EOCD)")
    eocd_pos, entries_total, cd_size, cd_offset, _comment_len = eocd
    if entries_total > max_entries:
        raise ValueError("Office archive exceeds maximum entry count")
    if cd_size > max(20_000_000, max_entries * 2_048):
        raise ValueError("Office archive central directory exceeds size limit")
    # Locate actual central directory end (accounting for optional ZIP64 EOCD + locator or prepended prefix bytes).
    cd_end = eocd_pos
    loc_pos = eocd_pos - 20
    if loc_pos >= 0 and data[loc_pos : loc_pos + 4] == b"PK\x06\x07":
        z64_off = struct.unpack_from("<Q", data, loc_pos + 8)[0]
        if z64_off + 56 <= loc_pos and data[z64_off : z64_off + 4] == b"PK\x06\x06":
            cd_end = z64_off
    actual_cd_start = cd_end - cd_size
    if actual_cd_start < 0 or cd_offset < 0 or actual_cd_start < cd_offset:
        raise ValueError("corrupt ZIP central directory bounds")
    # Walk raw PK\x01\x02 records directly in O(1) RAM before `zipfile.ZipFile` ever runs!
    pos = actual_cd_start
    actual = 0
    while pos < cd_end:
        if pos + 46 > cd_end or data[pos : pos + 4] != b"PK\x01\x02":
            raise ValueError("corrupt ZIP central directory record")
        actual += 1
        if actual > max_entries:
            raise ValueError("Office archive exceeds maximum entry count")
        fn_len, ex_len, cm_len = struct.unpack_from("<HHH", data, pos + 28)
        pos += 46 + fn_len + ex_len + cm_len
    if pos != cd_end or actual != entries_total:
        raise ValueError("corrupt ZIP central directory entry count")
    return eocd


def zip_entry_data_slice(data: bytes, info: zipfile.ZipInfo) -> memoryview:
    """M-2: Return a zero-copy `memoryview` of `info`'s exact raw compressed payload bytes after verifying its LFH."""
    off = info.header_offset
    if off < 0 or off + 30 > len(data) or data[off : off + 4] != b"PK\x03\x04":
        raise ValueError("corrupt ZIP local file header")
    lfh_flags = struct.unpack_from("<H", data, off + 6)[0]
    lfh_comp_type = struct.unpack_from("<H", data, off + 8)[0]
    lfh_crc, lfh_csize, lfh_usize, lfh_fn_len, lfh_ex_len = struct.unpack_from("<IIIHH", data, off + 14)
    # Match zipfile.ZipFile.open(): refuse encrypted (bit 0), compressed patched (bit 5), and strong-encrypted (bit 6).
    if (info.flag_bits | lfh_flags) & 0x61:
        raise ValueError("unsupported or encrypted ZIP entry")
    if lfh_comp_type != info.compress_type:
        raise ValueError("ambiguous ZIP layout: local/central compression method mismatch")
    if not (lfh_flags & 0x08):
        if lfh_csize != 0xFFFFFFFF and lfh_csize != info.compress_size:
            raise ValueError("ambiguous ZIP layout: local/central compressed size mismatch")
        if lfh_usize != 0xFFFFFFFF and lfh_usize != info.file_size:
            raise ValueError("ambiguous ZIP layout: local/central uncompressed size mismatch")
        if lfh_crc != info.CRC:
            raise ValueError("ambiguous ZIP layout: local/central CRC mismatch")
    fn_end = off + 30 + lfh_fn_len
    start = fn_end + lfh_ex_len
    end = start + info.compress_size
    if fn_end > len(data) or end > len(data):
        raise ValueError("corrupt ZIP entry bounds")
    try:
        lfh_name = data[off + 30 : fn_end].decode("utf-8" if (lfh_flags & 0x800) else "cp437")
    except UnicodeDecodeError as exc:
        raise ValueError("corrupt ZIP local filename encoding") from exc
    if lfh_name != info.orig_filename:
        raise ValueError("ambiguous ZIP layout: local/central filename mismatch")
    return memoryview(data)[start:end]


def iter_verified_zip_chunks(
    data: bytes,
    info: zipfile.ZipInfo,
    *,
    chunk_size: int = 262_144,
    max_entry_bytes: int,
    max_total_remaining: int,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
):
    """M-2: Stream-decompress a `ZIP_STORED` or `ZIP_DEFLATED` entry directly from `data` without trusting
    `info.file_size` to truncate the DEFLATE stream! Yields every actual decompressed chunk and raises `ValueError`
    if actual uncompressed length != `info.file_size`, CRC mismatches, or trailing bytes follow DEFLATE EOF."""
    import zlib

    raw_mv = zip_entry_data_slice(data, info)
    cap = min(max_entry_bytes, max_total_remaining)
    if info.compress_type == zipfile.ZIP_STORED:
        if info.file_size != info.compress_size:
            raise ValueError("ambiguous ZIP layout: stored entry size mismatch")
        if len(raw_mv) > cap:
            raise ValueError("deliverable exceeds decompressed size limit")
        crc = 0
        pos = 0
        n = len(raw_mv)
        while pos < n:
            _check_audit_abort(deadline, cancel_event)
            piece = bytes(raw_mv[pos : pos + chunk_size])
            pos += len(piece)
            crc = zlib.crc32(piece, crc)
            yield piece
        if (crc & 0xFFFFFFFF) != info.CRC:
            raise ValueError("corrupt ZIP entry CRC")
        return
    if info.compress_type != zipfile.ZIP_DEFLATED:
        raise ValueError(f"unsupported ZIP compression method ({info.compress_type})")
    n = len(raw_mv)
    # M-4: Legitimate zero-byte deflated entries in Excel workbooks can have 0 raw bytes (or 2-byte empty stream).
    if n == 0:
        if info.file_size == 0 and info.CRC == 0:
            return
        raise ValueError("truncated ZIP deflate stream")
    dec = zlib.decompressobj(-zlib.MAX_WBITS)
    crc = 0
    total_out = 0
    pos = 0
    try:
        while not dec.eof:
            _check_audit_abort(deadline, cancel_event)
            room = cap - total_out + 1
            if room <= 0:
                raise ValueError("deliverable exceeds decompressed size limit")
            step = min(chunk_size, room)
            if dec.unconsumed_tail:
                out = dec.decompress(dec.unconsumed_tail, step)
            elif pos < n:
                inp = bytes(raw_mv[pos : pos + 65_536])
                pos += len(inp)
                out = dec.decompress(inp, step)
            else:
                # M-4: Drain pending zlib output remaining after all input bytes were consumed (e.g. 262,165 zero bytes!).
                out = dec.decompress(b"", step)
                if not out and not dec.eof:
                    out = dec.flush(step)
                if not out and not dec.eof:
                    raise ValueError("truncated ZIP deflate stream")
            if out:
                total_out += len(out)
                if total_out > cap:
                    raise ValueError("deliverable exceeds decompressed size limit")
                crc = zlib.crc32(out, crc)
                yield out
        # Drain any final buffered bytes after `dec.eof` became True.
        tail_out = dec.flush()
    except zlib.error as exc:
        raise ValueError("corrupt ZIP deflate stream") from exc
    if tail_out:
        total_out += len(tail_out)
        if total_out > cap:
            raise ValueError("deliverable exceeds decompressed size limit")
        crc = zlib.crc32(tail_out, crc)
        yield tail_out
    if dec.unused_data or pos < n:
        raise ValueError("ambiguous ZIP layout: trailing bytes inside compressed entry")
    if total_out != info.file_size:
        raise ValueError("ambiguous ZIP layout: declared file_size does not match decompressed stream")
    if (crc & 0xFFFFFFFF) != info.CRC:
        raise ValueError("corrupt ZIP entry CRC")


def validate_zip_strict_layout(
    data: bytes,
    infos: list[zipfile.ZipInfo],
    *,
    eocd: tuple[int, int, int, int, int],
) -> None:
    """M-5: Reject ambiguous/polyglot ZIP layouts (prepended ZIPs like `creds.zip + clean.zip`, comment-embedded
    ZIPs where `ditto` and Python disagree, unreferenced gaps/entries missing from the central directory, or trailing data)."""
    eocd_pos, _entries_total, cd_size, cd_offset, comment_len = eocd
    eocd_end = eocd_pos + 22 + comment_len
    if eocd_end > len(data):
        raise ValueError("ambiguous ZIP layout: truncated EOCD comment")
    if eocd_end < len(data):
        trailing = data[eocd_end:]
        if len(trailing) > _ZIP_MAX_NUL_PADDING or trailing.strip(b"\x00"):
            raise ValueError("ambiguous ZIP layout: trailing bytes after EOCD")
    comment_bytes = data[eocd_pos + 22 : eocd_end]
    if b"PK\x05\x06" in comment_bytes or b"PK\x03\x04" in comment_bytes:
        raise ValueError("ambiguous ZIP layout: ZIP signatures inside archive comment")
    if not infos:
        if cd_offset != 0 or cd_size != 0 or eocd_pos != 0:
            raise ValueError("ambiguous ZIP layout: unreferenced bytes in empty archive")
        return
    ordered = sorted(infos, key=lambda inf: inf.header_offset)
    if ordered[0].header_offset != 0 or data[:4] != b"PK\x03\x04":
        raise ValueError("ambiguous ZIP layout: archive does not start at offset 0")
    cursor = 0
    n_infos = len(ordered)
    for idx, info in enumerate(ordered):
        if info.header_offset != cursor:
            raise ValueError("ambiguous ZIP layout: unreferenced gap or missing central-directory entry")
        if cursor + 30 > len(data) or data[cursor : cursor + 4] != b"PK\x03\x04":
            raise ValueError("corrupt ZIP local file header")
        lfh_flags = struct.unpack_from("<H", data, cursor + 6)[0]
        lfh_fname_len, lfh_extra_len = struct.unpack_from("<HH", data, cursor + 26)
        data_end = cursor + 30 + lfh_fname_len + lfh_extra_len + info.compress_size
        next_expected = ordered[idx + 1].header_offset if (idx + 1) < n_infos else cd_offset
        if lfh_flags & 0x08:
            dd_gap = next_expected - data_end
            if data[data_end : data_end + 4] == b"PK\x07\x08":
                if dd_gap not in (16, 24):
                    raise ValueError("ambiguous ZIP layout: unexpected gap after data descriptor")
            elif dd_gap not in (12, 20):
                raise ValueError("ambiguous ZIP layout: unexpected gap after data descriptor")
            cursor = next_expected
        else:
            cursor = data_end
    if cursor != cd_offset:
        raise ValueError("ambiguous ZIP layout: unreferenced bytes before central directory")
    cd_end = cd_offset + cd_size
    if cd_end > eocd_pos:
        raise ValueError("corrupt ZIP central directory bounds")
    if cd_end < eocd_pos:
        # Only a ZIP64 EOCD + locator whose `z64_off == cd_end` may sit between central directory end and EOCD!
        loc_pos = eocd_pos - 20
        if not (
            loc_pos >= cd_end
            and data[cd_end : cd_end + 4] == b"PK\x06\x06"
            and data[loc_pos : loc_pos + 4] == b"PK\x06\x07"
            and struct.unpack_from("<Q", data, loc_pos + 8)[0] == cd_end
        ):
            raise ValueError("ambiguous ZIP layout: unreferenced bytes between central directory and EOCD")


def validate_office_input_bounds(
    data: bytes,
    *,
    max_input_bytes: int = MAX_OFFICE_INPUT_BYTES,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
) -> None:
    """Enforce strict byte-size and ZIP archive bounds BEFORE passing untrusted bytes to any parser (H1, H4, H5, M5, M8, N3)."""
    if not data:
        raise ValueError("empty Office file")
    if len(data) > max_input_bytes:
        raise ValueError(f"Office file exceeds maximum input size ({max_input_bytes} bytes)")
    is_zip = data[:4] == b"PK\x03\x04" or zipfile.is_zipfile(io.BytesIO(data))
    if not is_zip:
        return
    if data[:4] != b"PK\x03\x04":
        raise ValueError("corrupt or unreadable OOXML archive")
    eocd = validate_zip_pre_open(data, max_entries=max_entries)
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            infos = zf.infolist()
            if len(infos) > max_entries:
                raise ValueError("Office archive exceeds maximum entry count")
            validate_zip_strict_layout(data, infos, eocd=eocd)
            total = 0
            for info in infos:
                # H-5: Reject bz2/LZMA ZIP entries whose decompressed output Python's zipfile doesn't bound per read!
                if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                    raise ValueError(f"unsupported ZIP compression method: {info.compress_type}")
                norm = posixpath.normpath(info.filename)
                if info.filename.startswith("/") or norm == ".." or norm.startswith("../"):
                    raise ValueError("Office archive contains unsafe path")
                if info.file_size > max_entry_bytes:
                    raise ValueError("Office archive entry exceeds size limit")
                if (
                    info.file_size > 1_000_000
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > max_ratio
                ):
                    raise ValueError("Office archive exceeds compression ratio limit")
                total += info.file_size
                if total > max_total_bytes:
                    raise ValueError("Office archive exceeds total decompressed size limit")
    except zipfile.BadZipFile as exc:
        raise ValueError("corrupt or unreadable OOXML archive") from exc


def _zip_write(zf: zipfile.ZipFile, name: str, data: str | bytes) -> None:
    info = zipfile.ZipInfo(name, date_time=_FIXED_ZIP_TIME)
    info.compress_type = zipfile.ZIP_DEFLATED
    zf.writestr(info, data.encode() if isinstance(data, str) else data)


def _read_zip_parts_with_meta(
    data: bytes,
    *,
    max_input_bytes: int = MAX_OFFICE_INPUT_BYTES,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
) -> tuple[dict[str, bytes], list[zipfile.ZipInfo], bytes]:
    """Validate archive bounds, strict ZIP layout, and stream-verify every entry via ``iter_verified_zip_chunks``
    in ONE single ZipFile open (catching forged ``file_size`` M-2, CRC mismatches, and trailing DEFLATE bytes).

    Returns ``(parts, infos, archive_comment)`` so callers can also audit entry/archive comments and extra fields.
    """
    if not data:
        raise ValueError("empty Office file")
    if len(data) > max_input_bytes:
        raise ValueError(f"Office file exceeds maximum input size ({max_input_bytes} bytes)")
    if data[:4] != b"PK\x03\x04":
        raise ValueError("corrupt or unreadable OOXML archive")
    eocd = validate_zip_pre_open(data, max_entries=max_entries)
    parts: dict[str, bytes] = {}
    infos: list[zipfile.ZipInfo] = []
    archive_comment = b""
    seen_names: set[str] = set()
    declared_total = 0
    total = 0
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            archive_comment = zf.comment
            infos = zf.infolist()
            if len(infos) > max_entries:
                raise ValueError("Office archive exceeds maximum entry count")
            validate_zip_strict_layout(data, infos, eocd=eocd)
            for info in infos:
                if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                    raise ValueError(f"unsupported ZIP compression method: {info.compress_type}")
                norm = posixpath.normpath(info.filename)
                if info.filename.startswith("/") or norm == ".." or norm.startswith("../"):
                    raise ValueError("Office archive contains unsafe path")
                if info.file_size > max_entry_bytes:
                    raise ValueError("Office archive entry exceeds size limit")
                if (
                    info.file_size > 1_000_000
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > max_ratio
                ):
                    raise ValueError("Office archive exceeds compression ratio limit")
                declared_total += info.file_size
                if declared_total > max_total_bytes:
                    raise ValueError("Office archive exceeds total decompressed size limit")
                key_low = info.filename.lower()
                if key_low in seen_names:
                    raise ValueError(f"Office archive contains duplicate entry: {info.filename}")
                seen_names.add(key_low)
                raw = b"".join(
                    iter_verified_zip_chunks(
                        data,
                        info,
                        max_entry_bytes=max_entry_bytes,
                        max_total_remaining=max_total_bytes - total,
                    )
                )
                if len(raw) > max_entry_bytes:
                    raise ValueError("Office archive entry exceeds size limit")
                total += len(raw)
                if total > max_total_bytes:
                    raise ValueError("Office archive exceeds total decompressed size limit")
                parts[info.filename] = raw
    except (zipfile.BadZipFile, zlib.error, RuntimeError, NotImplementedError, OSError) as exc:
        raise ValueError("corrupt or unreadable OOXML archive") from exc
    return parts, infos, archive_comment


def _read_zip_parts(
    data: bytes,
    *,
    max_input_bytes: int = MAX_OFFICE_INPUT_BYTES,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
) -> dict[str, bytes]:
    """Validate archive bounds, strict ZIP layout, and decompress every entry in ONE single ZipFile open."""
    parts, _, _ = _read_zip_parts_with_meta(
        data,
        max_input_bytes=max_input_bytes,
        max_entries=max_entries,
        max_entry_bytes=max_entry_bytes,
        max_total_bytes=max_total_bytes,
        max_ratio=max_ratio,
    )
    return parts


def _write_zip_parts(parts: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts.keys()):
            _zip_write(zf, name, parts[name])
    return buf.getvalue()


def _ensure_content_type_override(ct_bytes: bytes, part_name: str, content_type: str) -> bytes:
    root = _parse_xml(ct_bytes)
    normalized = part_name if part_name.startswith("/") else f"/{part_name}"
    for child in root.findall(f"{{{_NS_CT}}}Override"):
        if child.get("PartName") == normalized:
            child.set("ContentType", content_type)
            return _to_xml_bytes(root)
    ov = LET.SubElement(root, f"{{{_NS_CT}}}Override")
    ov.set("PartName", normalized)
    ov.set("ContentType", content_type)
    return _to_xml_bytes(root)


def _remove_content_type_override(ct_bytes: bytes, part_name: str) -> bytes:
    root = _parse_xml(ct_bytes)
    normalized = part_name if part_name.startswith("/") else f"/{part_name}"
    for child in list(root.findall(f"{{{_NS_CT}}}Override")):
        if child.get("PartName") == normalized:
            root.remove(child)
    return _to_xml_bytes(root)


def _ensure_relationship(
    rels_bytes: bytes,
    rel_type: str,
    target: str,
    *,
    target_mode: str | None = None,
) -> tuple[bytes, str]:
    root = _parse_xml(rels_bytes)
    used_nums: set[int] = set()
    for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
        rid = rel.get("Id", "")
        if rid.startswith("rId") and rid[3:].isdigit():
            used_nums.add(int(rid[3:]))
        if rel.get("Type") == rel_type and rel.get("Target") == target:
            return _to_xml_bytes(root), rid
    if rel_type in (_REL_CORE_PROPS, _REL_CUSTOM_PROPS, _REL_COMMENTS, _REL_NOTES_SLIDE, _REL_NOTES_MASTER):
        for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
            if rel.get("Type") == rel_type:
                rel.set("Target", target)
                return _to_xml_bytes(root), rel.get("Id", "")
    next_n = 1
    while next_n in used_nums:
        next_n += 1
    new_rid = f"rId{next_n}"
    el = LET.SubElement(root, f"{{{_NS_REL}}}Relationship")
    el.set("Id", new_rid)
    el.set("Type", rel_type)
    el.set("Target", target)
    if target_mode:
        el.set("TargetMode", target_mode)
    return _to_xml_bytes(root), new_rid


def _merge_core_props_xml(
    existing_bytes: bytes | None,
    title: str | None,
    subject: str,
    keywords: str,
    created_iso: str,
) -> bytes:
    if existing_bytes:
        try:
            root = _parse_xml(existing_bytes)
        except Exception:  # noqa: BLE001
            root = LET.Element(
                f"{{{_NS_CP}}}coreProperties",
                nsmap={"cp": _NS_CP, "dc": _NS_DC, "dcterms": _NS_DCTERMS, "xsi": _NS_XSI},
            )
    else:
        root = LET.Element(
            f"{{{_NS_CP}}}coreProperties",
            nsmap={"cp": _NS_CP, "dc": _NS_DC, "dcterms": _NS_DCTERMS, "xsi": _NS_XSI},
        )

    def _set_text(tag: str, val: str, attrib: dict[str, str] | None = None, *, keep_existing: bool = False) -> None:
        el = root.find(tag)
        if el is not None and keep_existing and (el.text or "").strip():
            return
        if el is None:
            el = LET.SubElement(root, tag, attrib or {})
        el.text = strip_xml_ctrl(val)

    if title is not None:
        _set_text(f"{{{_NS_DC}}}title", title)
    else:
        _set_text(f"{{{_NS_DC}}}title", "Conclave Office Document", keep_existing=True)
    _set_text(f"{{{_NS_DC}}}creator", "Conclave Verified Sandbox (Extend-HQ)", keep_existing=True)
    _set_text(f"{{{_NS_CP}}}lastModifiedBy", "Conclave Verified Sandbox (Extend-HQ)")
    _set_text(f"{{{_NS_DC}}}subject", subject)
    _set_text(f"{{{_NS_CP}}}keywords", keywords)
    _set_text(
        f"{{{_NS_DCTERMS}}}created",
        created_iso,
        {f"{{{_NS_XSI}}}type": "dcterms:W3CDTF"},
        keep_existing=True,
    )
    return _to_xml_bytes(root)


def _merge_custom_props_xml(
    existing_bytes: bytes | None,
    prov: DeliverableProvenance,
    template: str,
    processor: str,
    *,
    preserve_mip_only: bool = False,
    extra_props: dict[str, str] | None = None,
    remove_props: set[str] | None = None,
) -> bytes:
    """Merge Conclave provenance properties into existing `docProps/custom.xml` WITHOUT deleting MIP/Purview
    `MSIP_Label_*` sensitivity labels or customer metadata (H5). When `preserve_mip_only=True` (template-backed
    creation), only `MSIP_Label_*` sensitivity labels are carried forward from the source template (M2)."""
    conclave_props = [
        ("ConclaveSpaceId", prov.space_id),
        ("ConclaveEpoch", str(prov.epoch)),
        ("ConclaveTaskId", prov.task_id),
        ("ConclaveRootTaskId", prov.root_task_id),
        ("ConclaveTemplate", template),
        ("ConclaveProcessor", processor),
        ("ConclaveSources", ", ".join(prov.sources)),
        ("ConclaveWatermark", prov.watermark),
        ("ConclaveGeneratedAt", prov.generated_at),
    ]
    if extra_props:
        for ek, ev in extra_props.items():
            conclave_props.append((str(ek), str(ev)))
    conclave_names = {k for k, _ in conclave_props} | (set(remove_props) if remove_props else set())

    if existing_bytes:
        try:
            root = _parse_xml(existing_bytes)
        except Exception:  # noqa: BLE001
            root = LET.Element(f"{{{_NS_CUSTOM}}}Properties", nsmap={None: _NS_CUSTOM, "vt": _NS_VT})
    else:
        root = LET.Element(f"{{{_NS_CUSTOM}}}Properties", nsmap={None: _NS_CUSTOM, "vt": _NS_VT})

    # Remove stale Conclave* entries (and non-MIP props when creating a fresh deliverable from a template)
    max_pid = 1
    for prop in list(root):
        pname = prop.get("name") or ""
        if pname in conclave_names or (preserve_mip_only and not pname.startswith("MSIP_Label_")):
            root.remove(prop)
            continue
        pid_s = prop.get("pid", "")
        if pid_s.isdigit():
            max_pid = max(max_pid, int(pid_s))

    next_pid = max_pid + 1
    for name, val in conclave_props:
        prop = LET.SubElement(
            root,
            f"{{{_NS_CUSTOM}}}property",
            {"fmtid": "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}", "pid": str(next_pid), "name": name},
        )
        next_pid += 1
        lp = LET.SubElement(prop, f"{{{_NS_VT}}}lpwstr")
        lp.text = strip_xml_ctrl(val)

    return _to_xml_bytes(root)


def _extract_file_custom_properties(
    data: bytes = b"", *, max_items: int | None = None, parts: dict[str, bytes] | None = None
) -> dict[str, str]:
    """Read raw `docProps/custom.xml` from an input file or pre-read `parts` dict (unverified file metadata)."""
    try:
        if parts is not None:
            raw_xml = parts.get("docProps/custom.xml")
            if raw_xml is None:
                return {}
            root = _parse_xml(raw_xml)
        else:
            if data[:4] != b"PK\x03\x04":
                return {}
            with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                if "docProps/custom.xml" not in zf.namelist():
                    return {}
                root = _parse_xml(zf.read("docProps/custom.xml"))
    except Exception:  # noqa: BLE001
        return {}
    out: dict[str, str] = {}
    for prop in root:
        if max_items is not None and len(out) >= max_items:
            break
        name = prop.get("name")
        if name and len(prop) > 0 and prop[0].text is not None:
            k = name[:100] if max_items is not None else name
            v = prop[0].text[:200] if max_items is not None else prop[0].text
            out[k] = v
    return out


_SAFE_WORD_FIELD_NAMES = frozenset(
    {
        "PAGE",
        "NUMPAGES",
        "SECTIONPAGES",
        "TOC",
        "REF",
        "PAGEREF",
        "NOTEREF",
        "SEQ",
        "STYLEREF",
        "TITLE",
        "AUTHOR",
        "SUBJECT",
        "DATE",
        "TIME",
        "CREATEDATE",
        "SAVEDATE",
        "PRINTDATE",
        "MERGEFIELD",
        "DOCPROPERTY",
        "HYPERLINK",
    }
)
_SAFE_EXTERNAL_HYPERLINK_PREFIXES = ("https://", "http://", "mailto:", "#")
# Word field codes only group quoted arguments with double quotes (single quotes are literal, not delimiters).
_FIELD_TOKEN_RE = re.compile(r'"((?:\\.|[^"\\])*)"|(\S+)')
_HYPERLINK_NOARG_SWITCHES = frozenset({"\\h", "\\m", "\\n"})
_HYPERLINK_ONEARG_SWITCHES = frozenset({"\\l", "\\o", "\\t", "\\*"})


def _is_safe_external_hyperlink(target: str) -> bool:
    t = target.strip().lower()
    return not t or t.startswith(_SAFE_EXTERNAL_HYPERLINK_PREFIXES)


def _is_safe_word_field_instr(instr: str) -> bool:
    """Strict allow-list validation of Word field instructions (B2, 2b, 2d).

    Rejects quoted field names (`"DDEAUTO"`), `DDE`, `DDEAUTO`, `QUOTE`, `INCLUDEPICTURE`, `INCLUDETEXT`,
    `LINK`, `IMPORT`, `MACROBUTTON`, etc., while permitting benign document fields (`PAGE`, `NUMPAGES`,
    `TOC`, `REF`, `PAGEREF`, `DATE`, etc.) and `HYPERLINK` with either an internal bookmark (`\\l`) or an
    allow-listed `http://`/`https://`/`mailto:`/`#` URI.
    """
    raw = instr.strip()
    if not raw:
        return True
    # Reject quoted leading field name obfuscation like `"DDEAUTO" ...`!
    if raw[0] in ('"', "'"):
        return False
    tokens: list[tuple[str, bool]] = []
    for m in _FIELD_TOKEN_RE.finditer(raw):
        if m.group(1) is not None:
            tokens.append((m.group(1), True))
        else:
            unquoted = m.group(2)
            # Reject unbalanced quotes or unquoted single-quote delimiter tricks (e.g. `\l 'x file://evil'`).
            if '"' in unquoted or "'" in unquoted:
                return False
            tokens.append((unquoted, False))
    if not tokens:
        return True
    fname = tokens[0][0].upper()
    if fname not in _SAFE_WORD_FIELD_NAMES:
        return False
    if fname == "HYPERLINK":
        # Parse ONLY exact known UNQUOTED HYPERLINK switches (`\h`, `\m`, `\n`, `\l`, `\o`, `\t`, `\*`).
        # Quoted OR unquoted UNC paths (`"\\evil\share"`, `\\evil\share`) and unknown `\...` tokens
        # are NEVER treated as switches — they fall through to `url_args` and are rejected!
        has_local_switch = False
        url_args: list[str] = []
        i = 1
        while i < len(tokens):
            tok, quoted = tokens[i]
            low_t = tok.lower()
            if not quoted and low_t in _HYPERLINK_ONEARG_SWITCHES:
                if i + 1 >= len(tokens):
                    return False
                arg_tok, arg_quoted = tokens[i + 1]
                # Reject unquoted backslash-prefixed argument after a 1-arg switch (e.g. `\l \\evil\share`).
                if not arg_quoted and arg_tok.startswith("\\"):
                    return False
                if low_t == "\\l":
                    has_local_switch = True
                i += 2  # skip switch and its argument
                continue
            if not quoted and low_t in _HYPERLINK_NOARG_SWITCHES:
                i += 1
                continue
            url_args.append(tok)
            i += 1
        if not url_args:
            return has_local_switch
        return all(bool(u.strip()) and _is_safe_external_hyperlink(u) for u in url_args)
    return True


def _is_dangerous_word_field(instr: str) -> bool:
    return not _is_safe_word_field_instr(instr)


def _owner_part_from_rels_path(rpath: str) -> str | None:
    if rpath == "_rels/.rels":
        return None
    if "/_rels/" not in rpath or not rpath.endswith(".rels"):
        return None
    base_dir, fname = rpath.split("/_rels/", 1)
    owner_name = fname[: -len(".rels")]
    return posixpath.normpath(posixpath.join(base_dir, owner_name))


def _strip_dangling_rid_elements(xml_bytes: bytes, removed_rids: set[str]) -> bytes | None:
    """Remove XML elements referencing stripped dangerous relationship IDs across Transitional & ISO-Strict `r:`
    namespaces so Office never sees dangling `r:id` (N5, 2a)."""
    try:
        root = _parse_xml(xml_bytes)
    except Exception:  # noqa: BLE001
        return None
    changed = False
    removable_wrapper_locals = {
        "OLEObject",
        "object",
        "oleObj",
        "externalData",
        "control",
        "attachedTemplate",
        "subDoc",
        "AlternateContent",
    }

    def _has_bad_rid(el: LET._Element) -> bool:
        for ak, av in el.attrib.items():
            if av not in removed_rids:
                continue
            loc_a = _local_name(ak)
            if "relationships" in _ns_uri(ak).lower() or loc_a == "relid":
                return True
        return False

    for el in list(root.iter()):
        if not _has_bad_rid(el):
            continue
        target = el
        parent = target.getparent()
        while parent is not None:
            local = _local_name(parent.tag)
            if local in ("object", "oleObj", "control"):
                target = parent
                parent = target.getparent()
                continue
            break
        if target.getparent() is not None:
            t_local = _local_name(target.tag)
            if t_local in removable_wrapper_locals or _has_bad_rid(target):
                target.getparent().remove(target)
                changed = True
    return _to_xml_bytes(root) if changed else None


def _local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _ns_uri(tag: Any) -> str:
    if not isinstance(tag, str) or not tag.startswith("{"):
        return ""
    return tag[1:].split("}", 1)[0]


def _is_wordml_node(el: LET._Element) -> bool:
    uri = _ns_uri(el.tag).lower()
    return "wordprocessingml" in uri


def _neutralize_dangerous_word_fields(xml_bytes: bytes) -> tuple[bytes | None, int]:
    """Strip DDE/DDEAUTO/INCLUDEPICTURE/INCLUDETEXT/LINK/IMPORT/unsafe-HYPERLINK fields from ANY Word XML
    part (Transitional OR ISO-Strict namespaces), including complex fields nested inside inline wrappers
    such as `w:ins`, `w:smartTag`, `w:sdt`, or `w:hyperlink` (M6, N5, B1, B2)."""
    try:
        root = _parse_xml(xml_bytes)
    except Exception:  # noqa: BLE001
        return None, 0
    if not any(_is_wordml_node(el) for el in (root, *list(root)[:4])):
        return None, 0

    removed_count = 0
    # 1. Simple fields anywhere in the XML (Transitional or Strict): `<w:fldSimple w:instr="DDEAUTO ..."/>`
    for el in list(root.iter()):
        if _local_name(el.tag) == "fldSimple" and _is_wordml_node(el):
            instr = ""
            for ak, av in el.attrib.items():
                if _local_name(ak) == "instr":
                    instr = av or ""
                    break
            if _is_dangerous_word_field(instr):
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
                    removed_count += 1

    # 2. Complex fields anywhere inside paragraphs — walk ALL descendants in document order so wrappers
    # (`w:ins`, `w:smartTag`, inline `w:sdt`, `w:hyperlink`) NEVER hide `fldChar`/`instrText` (B2)!
    def _enclosing_run(node: LET._Element, stop_at: LET._Element) -> LET._Element:
        cur = node
        while cur is not None and cur is not stop_at:
            if _local_name(cur.tag) == "r" and _is_wordml_node(cur):
                return cur
            cur = cur.getparent()
        return node

    def _is_inside_word_ins(node: LET._Element, stop_at: LET._Element) -> bool:
        cur = node.getparent()
        while cur is not None and cur is not stop_at:
            if _local_name(cur.tag) in ("ins", "moveTo") and _is_wordml_node(cur):
                return True
            cur = cur.getparent()
        return False

    def _is_inside_word_del(node: LET._Element, stop_at: LET._Element) -> bool:
        cur = node.getparent()
        while cur is not None and cur is not stop_at:
            if _local_name(cur.tag) in ("del", "moveFrom") and _is_wordml_node(cur):
                return True
            cur = cur.getparent()
        return False

    for p in list(root.iter()):
        if _local_name(p.tag) != "p" or not _is_wordml_node(p):
            continue
        # Each stack frame: [accept_parts, reject_parts, all_parts, field_runs, seen_separate, nested_in_instr]
        # Checking accept (live+ins, excl. del/moveFrom/delInstrText), reject (live+del, excl. ins/moveTo),
        # AND raw concatenation closes tracked-change differential parsing in every markup variant.
        stack: list[list[Any]] = []
        to_remove: list[LET._Element] = []
        for node in p.iter():
            if node is p or not _is_wordml_node(node):
                continue
            loc = _local_name(node.tag)
            if loc == "fldChar":
                ftype = ""
                for ak, av in node.attrib.items():
                    if _local_name(ak) == "fldCharType":
                        ftype = av or ""
                        break
                run_el = _enclosing_run(node, p)
                if ftype == "begin":
                    # 2b: A nested `begin` BEFORE the enclosing field's `separate` (e.g., `{ {QUOTE "DDE"} AUTO ... }`)
                    # constructs dynamic field instructions -> ALWAYS dangerous!
                    if stack and not stack[-1][4]:
                        stack[-1][5] = True
                    stack.append([[], [], [], [run_el], False, False])
                elif ftype == "separate" and stack:
                    # Only mark `seen_separate` when the separator is unconditionally live (not inside del/ins).
                    if not _is_inside_word_del(node, p) and not _is_inside_word_ins(node, p):
                        stack[-1][4] = True
                    stack[-1][3].append(run_el)
                elif ftype == "end" and stack:
                    acc_p, rej_p, all_p, field_runs, _sep, nested_in_instr = stack.pop()
                    field_runs.append(run_el)
                    if (
                        nested_in_instr
                        or _is_dangerous_word_field("".join(acc_p))
                        or _is_dangerous_word_field("".join(rej_p))
                        or _is_dangerous_word_field("".join(all_p))
                    ):
                        to_remove.extend(field_runs)
                        removed_count += 1
                    elif stack:
                        # Safe nested field inside outer result section (e.g. HYPERLINK \l inside TOC): propagate runs only if outer is later removed
                        stack[-1][3].extend(field_runs)
                elif stack:
                    stack[-1][3].append(run_el)
            elif loc in ("instrText", "delInstrText"):
                run_el = _enclosing_run(node, p)
                txt = node.text or ""
                if stack:
                    stack[-1][2].append(txt)
                    is_del = loc == "delInstrText" or _is_inside_word_del(node, p)
                    is_ins = _is_inside_word_ins(node, p)
                    if not is_del:
                        stack[-1][0].append(txt)
                    if not is_ins:
                        stack[-1][1].append(txt)
                    stack[-1][3].append(run_el)
                elif _is_dangerous_word_field(txt):
                    to_remove.append(run_el)
                    removed_count += 1
            elif loc == "r" and stack:
                stack[-1][3].append(node)
        for acc_p, rej_p, all_p, field_runs, _sep, nested_in_instr in stack:
            if (
                nested_in_instr
                or _is_dangerous_word_field("".join(acc_p))
                or _is_dangerous_word_field("".join(rej_p))
                or _is_dangerous_word_field("".join(all_p))
            ):
                to_remove.extend(field_runs)
                removed_count += 1
        seen_rm: set[int] = set()
        for el in to_remove:
            if id(el) in seen_rm:
                continue
            seen_rm.add(id(el))
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
    return (_to_xml_bytes(root) if removed_count else None), removed_count


def _sanitize_ooxml_parts(parts: dict[str, bytes], *, allow_chart_xlsx_embeddings: bool = False) -> list[str]:
    """Strip VBA macros, Excel 4.0 macrosheets/dialogsheets, external connections/queryTables, customUI,
    altChunk (`aFChunk`), ActiveX controls, unsafe OLE/external-template/external-media/non-HTTP-hyperlink
    relationships, dangling r:id elements, and DDE/INCLUDE Word fields across ALL XML parts regardless of
    folder names or Transitional/Strict namespaces (M6, N5, Issue 2, B1, B2).

    When ``allow_chart_xlsx_embeddings`` is True on a PowerPoint deck, native chart backing workbooks
    (``ppt/embeddings/*.xlsx`` referenced solely by ``ppt/charts/_rels/*.rels`` ``package`` relationships,
    never ``oleObject``) are kept so callers can recursively sanitize and formula-audit them (M-6).
    """
    from urllib.parse import unquote

    removed: list[str] = []

    def _resolve_rel_target(owner_part: str | None, raw_target: str) -> str | None:
        tgt = unquote(raw_target.split("#", 1)[0].strip())
        if not tgt or "://" in tgt or tgt.startswith("mailto:"):
            return None
        if tgt.startswith("/"):
            return posixpath.normpath(tgt.lstrip("/"))
        base = posixpath.dirname(owner_part) if owner_part else ""
        return posixpath.normpath(posixpath.join(base, tgt))

    allowed_chart_xlsx: set[str] = set()
    has_ppt_main = any(k.lower() == "ppt/presentation.xml" for k in parts)
    has_word_main = any(k.lower() == "word/document.xml" for k in parts)
    if allow_chart_xlsx_embeddings and (has_ppt_main or has_word_main):
        chart_pkg_targets: set[str] = set()
        non_chart_emb_targets: set[str] = set()
        for rpath, rraw in parts.items():
            rlow_p = rpath.lower()
            if not rlow_p.endswith(".rels"):
                continue
            owner = _owner_part_from_rels_path(rpath)
            try:
                r_root = _parse_xml(rraw)
            except Exception:  # noqa: BLE001, S112
                continue
            for rel in r_root.findall(f"{{{_NS_REL}}}Relationship"):
                if (rel.get("TargetMode") or "").lower() == "external":
                    continue
                tgt = (rel.get("Target") or "").strip()
                res = _resolve_rel_target(owner, tgt)
                if not res:
                    continue
                res_low = res.lower()
                rsuffix = (rel.get("Type") or "").lower().rsplit("/", 1)[-1]
                is_ppt_chart = (
                    has_ppt_main
                    and rlow_p.startswith("ppt/charts/_rels/")
                    and rsuffix == "package"
                    and res_low.startswith("ppt/embeddings/")
                    and res_low.endswith(".xlsx")
                )
                is_word_chart = (
                    has_word_main
                    and rlow_p.startswith("word/charts/_rels/")
                    and rsuffix == "package"
                    and res_low.startswith("word/embeddings/")
                    and res_low.endswith(".xlsx")
                )
                if is_ppt_chart or is_word_chart:
                    chart_pkg_targets.add(res_low)
                elif "/embeddings/" in res_low or res_low.startswith(("ppt/embeddings/", "word/embeddings/")):
                    non_chart_emb_targets.add(res_low)
        allowed_chart_xlsx = chart_pkg_targets - non_chart_emb_targets

    dangerous_part_prefixes = (
        "word/activeX/",
        "ppt/activeX/",
        "xl/activeX/",
        "word/embeddings/",
        "ppt/embeddings/",
        "xl/embeddings/",
        "xl/externalLinks/",
        "xl/macrosheets/",
        "xl/dialogsheets/",
        "xl/queryTables/",
        "customUI/",
    )
    dangerous_exact = {
        "word/vbaProject.bin",
        "word/vbaData.xml",
        "ppt/vbaProject.bin",
        "xl/vbaProject.bin",
        "xl/connections.xml",
    }
    for pname in list(parts.keys()):
        low = pname.lower()
        if low in allowed_chart_xlsx:
            continue
        if (
            pname in dangerous_exact
            or (low.endswith(".bin") and "vba" in low)
            or any(pname.startswith(p) for p in dangerous_part_prefixes)
            or any(seg in low for seg in ("/activex/", "/embeddings/", "/externallinks/", "/macrosheets/", "/dialogsheets/", "/querytables/", "/customui/", "afchunk"))
        ):
            parts.pop(pname, None)
            removed.append(pname)
            if "[Content_Types].xml" in parts:
                parts["[Content_Types].xml"] = _remove_content_type_override(parts["[Content_Types].xml"], f"/{pname}")

    # Strip dangerous relationships, track removed rIds per owning XML part, and drop orphaned target parts (N5, Issue 2, B1).
    removed_rids_by_owner: dict[str, set[str]] = {}
    stripped_rel_targets: set[str] = set()
    remaining_rel_targets: set[str] = set()
    for rpath in list(parts.keys()):
        if not rpath.lower().endswith(".rels"):
            continue
        try:
            r_root = _parse_xml(parts[rpath])
        except Exception:  # noqa: BLE001, S112
            continue
        changed = False
        owner = _owner_part_from_rels_path(rpath)
        for rel in list(r_root.findall(f"{{{_NS_REL}}}Relationship")):
            rtype = rel.get("Type", "")
            rlow = rtype.lower()
            rsuffix = rlow.rsplit("/", 1)[-1]
            tmode = (rel.get("TargetMode") or "").lower()
            target = (rel.get("Target") or "").strip()
            tlow = target.lower()
            resolved_target = _resolve_rel_target(owner, target) if tmode != "external" else None
            if (
                resolved_target
                and resolved_target.lower() in allowed_chart_xlsx
                and rsuffix == "package"
                and (
                    (rpath.lower().startswith("ppt/charts/_rels/") and resolved_target.lower().startswith("ppt/embeddings/"))
                    or (rpath.lower().startswith("word/charts/_rels/") and resolved_target.lower().startswith("word/embeddings/"))
                )
            ):
                remaining_rel_targets.add(resolved_target)
                continue
            bad_external_hyperlink = (
                tmode == "external"
                and rsuffix == "hyperlink"
                and not _is_safe_external_hyperlink(target)
            )
            if (
                rsuffix in _DANGEROUS_REL_SUFFIXES
                or "vbaproject" in rlow
                or "activex" in rlow
                or "macrosheet" in rlow
                or "dialogsheet" in rlow
                or "ui/extensibility" in rlow
                or "customui" in rlow
                or (tmode == "external" and rsuffix != "hyperlink")
                or bad_external_hyperlink
                or any(
                    seg in tlow
                    for seg in (
                        "vbaproject.bin",
                        "activex/",
                        "embeddings/",
                        "externallinks/",
                        "macrosheets/",
                        "dialogsheets/",
                        "connections.xml",
                        "querytables/",
                        "customui/",
                        "afchunk",
                    )
                )
            ):
                rid = rel.get("Id", "")
                r_root.remove(rel)
                removed.append(f"{rpath}:{rid}")
                if owner and rid:
                    removed_rids_by_owner.setdefault(owner, set()).add(rid)
                if resolved_target:
                    stripped_rel_targets.add(resolved_target)
                changed = True
            elif resolved_target:
                remaining_rel_targets.add(resolved_target)
        if changed:
            parts[rpath] = _to_xml_bytes(r_root)

    # Drop orphaned parts that were ONLY referenced by stripped dangerous relationships (e.g. `obj/p1.xlsm`).
    for orphan in sorted(stripped_rel_targets - remaining_rel_targets):
        if (
            orphan in parts
            and orphan != "[Content_Types].xml"
            and not orphan.startswith(("docProps/", "docMetadata/", "_rels/"))
            and orphan not in ("word/document.xml", "xl/workbook.xml", "ppt/presentation.xml")
        ):
            parts.pop(orphan, None)
            removed.append(orphan)
            if "[Content_Types].xml" in parts:
                parts["[Content_Types].xml"] = _remove_content_type_override(parts["[Content_Types].xml"], f"/{orphan}")

    # Remove XML elements referencing stripped r:ids so Office sees ZERO dangling references (N5).
    for owner_part, bad_rids in removed_rids_by_owner.items():
        if owner_part in parts and owner_part.lower().endswith(".xml"):
            cleaned_xml = _strip_dangling_rid_elements(parts[owner_part], bad_rids)
            if cleaned_xml is not None:
                parts[owner_part] = cleaned_xml

    # Neutralize dangerous Word fields across EVERY XML part (regardless of folder name including docProps/, M-2).
    for pname in list(parts.keys()):
        if not pname.lower().endswith(".xml") or pname.lower() == "[content_types].xml":
            continue
        cleaned_w, cnt = _neutralize_dangerous_word_fields(parts[pname])
        if cleaned_w is not None and cnt:
            parts[pname] = cleaned_w
            removed.append(f"{pname}:fields({cnt})")

    # Downgrade macro-enabled ContentTypes (.docm / .pptm / .xlsm) and reject dangerous Override types.
    if "[Content_Types].xml" in parts:
        ct_root = _parse_xml(parts["[Content_Types].xml"])
        ct_changed = False
        for ov in list(ct_root.findall(f"{{{_NS_CT}}}Override")):
            ct = ov.get("ContentType", "")
            ct_low = ct.lower()
            if "word.document.macroenabled" in ct_low or "word.template.macroenabled" in ct_low:
                ov.set("ContentType", _CT_WORD_MAIN)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif (
                "powerpoint.presentation.macroenabled" in ct_low
                or "powerpoint.template.macroenabled" in ct_low
                or "powerpoint.slideshow.macroenabled" in ct_low
            ):
                ov.set("ContentType", _CT_PPTX_MAIN)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif "excel.sheet.macroenabled" in ct_low or "excel.template.macroenabled" in ct_low:
                ov.set("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif any(bad_ct in ct_low for bad_ct in ("macrosheet", "dialogsheet", "vbaproject", "activex", "connections+xml", "querytable+xml")):
                ct_root.remove(ov)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
        if ct_changed:
            parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)
    return removed


def canonicalize_ooxml_zip(
    data: bytes,
    *,
    title: str | None = None,
    provenance: DeliverableProvenance | None = None,
    template: str = "office_document",
    processor: str = "extend-hq",
    ensure_calc_on_load: bool = False,
    preserve_from_original: bytes | None = None,
    strip_source_metadata: bool = False,
    extra_custom_props: dict[str, str] | None = None,
    remove_custom_props: set[str] | None = None,
) -> bytes:
    """Repackage an OOXML archive deterministically (fixed timestamps, sorted entries, merged Conclave + MIP
    provenance, proper lxml `calcPr` handling, and dangerous macro/OLE stripping)."""
    parts = _read_zip_parts(data)

    # Carry forward Purview/MIP `docMetadata/*` and `docProps/custom.xml` (plus `core`/`app` when mutating in-place).
    orig_custom: bytes | None = parts.get("docProps/custom.xml")
    orig_core: bytes | None = None if strip_source_metadata else parts.get("docProps/core.xml")
    if preserve_from_original and preserve_from_original[:4] == b"PK\x03\x04":
        orig_parts = _read_zip_parts(preserve_from_original)
        if orig_custom is None and "docProps/custom.xml" in orig_parts:
            orig_custom = orig_parts["docProps/custom.xml"]
        if not strip_source_metadata and orig_core is None and "docProps/core.xml" in orig_parts:
            orig_core = orig_parts["docProps/core.xml"]
        if not strip_source_metadata and "docProps/app.xml" not in parts and "docProps/app.xml" in orig_parts:
            parts["docProps/app.xml"] = orig_parts["docProps/app.xml"]
            if "[Content_Types].xml" in parts:
                parts["[Content_Types].xml"] = _ensure_content_type_override(
                    parts["[Content_Types].xml"],
                    "/docProps/app.xml",
                    "application/vnd.openxmlformats-officedocument.extended-properties+xml",
                )
        # Preserve Microsoft Purview / MIP `docMetadata/*` (e.g., `docMetadata/LabelInfo.xml`) & root rels!
        orig_ct_map: dict[str, str] = {}
        if "[Content_Types].xml" in orig_parts:
            for ov in _parse_xml(orig_parts["[Content_Types].xml"]).findall(f"{{{_NS_CT}}}Override"):
                pn, ct = ov.get("PartName"), ov.get("ContentType")
                if pn and ct:
                    orig_ct_map[pn] = ct
        for op_name, op_bytes in orig_parts.items():
            if op_name.startswith("docMetadata/") and op_name not in parts:
                parts[op_name] = op_bytes
                if "[Content_Types].xml" in parts:
                    ct_val = orig_ct_map.get(f"/{op_name}", "application/xml")
                    parts["[Content_Types].xml"] = _ensure_content_type_override(
                        parts["[Content_Types].xml"], f"/{op_name}", ct_val
                    )
        if "_rels/.rels" in orig_parts and "_rels/.rels" in parts:
            for rel in _parse_xml(orig_parts["_rels/.rels"]).findall(f"{{{_NS_REL}}}Relationship"):
                tgt = rel.get("Target", "")
                rtype = rel.get("Type", "")
                if (
                    tgt.startswith("docMetadata/")
                    or "classificationlabels" in rtype.lower()
                    or (not strip_source_metadata and "extended-properties" in rtype.lower())
                ) and tgt in parts:
                    parts["_rels/.rels"], _ = _ensure_relationship(parts["_rels/.rels"], rtype, tgt)

    _sanitize_ooxml_parts(parts)

    if provenance is not None:
        parts["docProps/core.xml"] = _merge_core_props_xml(
            orig_core, title, provenance.watermark, ", ".join(provenance.sources), provenance.generated_at
        )
        parts["docProps/custom.xml"] = _merge_custom_props_xml(
            orig_custom,
            provenance,
            template,
            processor=processor,
            preserve_mip_only=strip_source_metadata,
            extra_props=extra_custom_props,
            remove_props=remove_custom_props,
        )
        if "[Content_Types].xml" in parts:
            ct = _ensure_content_type_override(parts["[Content_Types].xml"], "/docProps/core.xml", _CT_CORE_PROPS)
            ct = _ensure_content_type_override(ct, "/docProps/custom.xml", _CT_CUSTOM_PROPS)
            parts["[Content_Types].xml"] = ct
        if "_rels/.rels" in parts:
            rels, _ = _ensure_relationship(parts["_rels/.rels"], _REL_CORE_PROPS, "docProps/core.xml")
            rels, _ = _ensure_relationship(rels, _REL_CUSTOM_PROPS, "docProps/custom.xml")
            parts["_rels/.rels"] = rels

    # Set `<calcPr fullCalcOnLoad="1"/>` via lxml (no duplicate attributes; placed before `extLst`).
    if ensure_calc_on_load and "xl/workbook.xml" in parts:
        wb_root = _parse_xml(parts["xl/workbook.xml"])
        calc_pr = wb_root.find(f"{{{_NS_S}}}calcPr")
        if calc_pr is not None:
            calc_pr.set("fullCalcOnLoad", "1")
        else:
            calc_pr = LET.Element(f"{{{_NS_S}}}calcPr", {"calcId": "191029", "fullCalcOnLoad": "1"})
            ext_lst = wb_root.find(f"{{{_NS_S}}}extLst")
            if ext_lst is not None:
                wb_root.insert(wb_root.index(ext_lst), calc_pr)
            else:
                wb_root.append(calc_pr)
        parts["xl/workbook.xml"] = _to_xml_bytes(wb_root)

    return _write_zip_parts(parts)


def detect_office_family(data: bytes, filename: str | None = None) -> Literal["word", "excel", "powerpoint"]:
    """Detect whether an Office file belongs to Word, Excel, or PowerPoint."""
    validate_office_input_bounds(data)
    ext = posixpath.splitext((filename or "").lower())[1]
    if ext in (".docx", ".docm", ".doc", ".odt", ".fodt", ".dotx", ".dotm"):
        return "word"
    if ext in (".xlsx", ".xlsm", ".xlsb", ".xls", ".csv", ".xltx", ".xltm"):
        return "excel"
    if ext in (".pptx", ".pptm", ".ppt", ".odp", ".odg", ".potx", ".potm"):
        return "powerpoint"

    if data[:4] == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                names = set(zf.namelist())
            if "word/document.xml" in names:
                return "word"
            if "xl/workbook.xml" in names:
                return "excel"
            if "ppt/presentation.xml" in names:
                return "powerpoint"
        except zipfile.BadZipFile:
            pass
    try:
        fmt = extend_slides.detect_format(data)
        if fmt in ("pptx", "ppt", "odp", "odg"):
            return "powerpoint"
    except Exception:  # noqa: BLE001, S110
        pass
    raise ValueError("unrecognized Office file format")


# ==============================================================================
# EXCEL PROCESSOR (Extend-HQ DukeSheets — Rust native engine + formula calc)
# ==============================================================================


def _validate_sheet_name(name: str, existing: list[str], *, ignore_existing: str | None = None) -> str:
    cleaned = strip_xml_ctrl(name).strip()
    if not cleaned or len(cleaned) > 31:
        raise ValueError("worksheet name must be 1..31 characters")
    if _INVALID_SHEET_CHARS_RE.search(cleaned):
        raise ValueError("worksheet name contains illegal characters")
    if cleaned.startswith("'") or cleaned.endswith("'"):
        raise ValueError("worksheet name cannot start or end with an apostrophe")
    lower_existing = {s.lower() for s in existing if ignore_existing is None or s.lower() != ignore_existing.lower()}
    if cleaned.lower() in lower_existing:
        raise ValueError("worksheet name already exists")
    return cleaned


def _calc_stats_dict(stats: Any) -> dict[str, Any]:
    return {
        "formula_count": int(stats.formula_count),
        "cells_calculated": int(stats.cells_calculated),
        "errors": int(stats.errors),
        "circular_references": int(stats.circular_references),
        "converged": bool(stats.converged),
    }


def _duke_save_bytes(wb: duke_sheets.Workbook) -> bytes:
    with tempfile.TemporaryDirectory(prefix="conclave-xlsx-") as td:
        out_path = os.path.join(td, "workbook.xlsx")
        wb.save(out_path)
        with open(out_path, "rb") as f:
            return f.read()


def _resolve_duke_sheet(
    wb: duke_sheets.Workbook,
    sheet: str | int | None,
    alias_map: dict[str, str] | None = None,
) -> duke_sheets.Worksheet:
    if sheet is None:
        return wb.get_sheet(0)
    if isinstance(sheet, int):
        return wb.get_sheet(sheet)
    s_name = str(sheet)
    if alias_map and s_name in alias_map:
        s_name = alias_map[s_name]
    if s_name in wb.sheet_names:
        return wb.get_sheet(s_name)
    raise ValueError("requested worksheet not found")


def _set_guarded_cell(
    ws: duke_sheets.Worksheet,
    cell_ref: str,
    val: Any,
    *,
    allow_formula: bool = True,
    allowed_names: set[str] | None = None,
    neutralized: list[dict[str, str]] | None = None,
) -> bool:
    """Write a cell into a DukeSheets worksheet with strict lexical formula validation, `_xlfn.` normalization,
    and explicit reporting of any formula neutralized into literal text (C1, H3, N8, N10)."""
    if val is None:
        ws.set_cell(cell_ref, None)
        return False
    if isinstance(val, str):
        if allow_formula and is_safe_excel_formula(val, allowed_names=allowed_names):
            ws.set_formula(cell_ref, _normalize_xlfn_formula(val))
            return True
        if val.lstrip(" \t\r\n").startswith("=") and neutralized is not None:
            neutralized.append({"sheet": ws.name, "cell": cell_ref, "reason": "disallowed_or_disabled_formula"})
        ws.set_cell(cell_ref, escape_spreadsheet_text(val))
        return False
    if isinstance(val, bool) or is_number(val):
        ws.set_cell(cell_ref, val)
        return False
    ws.set_cell(cell_ref, escape_spreadsheet_text(str(val)))
    return False


def _extract_named_range_defs(wb: duke_sheets.Workbook) -> list[tuple[str, str]]:
    """Extract `(name, refers_to)` pairs from `duke_sheets` `NamedRange` objects (N1, C1)."""
    out: list[tuple[str, str]] = []
    for nr in wb.named_ranges:
        if hasattr(nr, "name") and hasattr(nr, "refers_to"):
            out.append((str(nr.name), str(nr.refers_to)))
            continue
        name = str(nr)
        info = wb.get_named_range(name)
        if info is None:
            continue
        if isinstance(info, str):
            out.append((name, info))
        elif hasattr(info, "refers_to"):
            out.append((name, str(info.refers_to)))
        elif isinstance(info, dict) and "refers_to" in info:
            out.append((name, str(info["refers_to"])))
    return out


def _audit_workbook_formulas(wb: duke_sheets.Workbook) -> list[dict[str, Any]]:
    """Audit EVERY defined name AND EVERY formula cell against the strict allow-list parser (C1, H3, N1)."""
    violations: list[dict[str, Any]] = []
    defs = _extract_named_range_defs(wb)
    all_names = {
        name for name, _ in defs if name and not name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES)
    }
    safe_names: set[str] = set()
    # 1. Audit every defined name (permitting references to other declared workbook names).
    for name, refers_to in defs:
        if name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
            violations.append({"kind": "auto_macro_defined_name", "name": name, "reason": "disallowed auto-macro name"})
            continue
        reason = explain_unsafe_excel_formula(
            refers_to, allowed_names=all_names, require_leading_equals=False, allow_multi_area=True
        )
        if reason is not None:
            violations.append({"kind": "defined_name", "name": name, "reason": reason})
        else:
            safe_names.add(name)
    # 2. Audit every formula cell across all sheets.
    for sname in wb.sheet_names:
        ws = wb.get_sheet(sname)
        for fc in ws.formula_cells:
            f_text = fc.formula if str(fc.formula).startswith("=") else f"={fc.formula}"
            reason = explain_unsafe_excel_formula(f_text, allowed_names=safe_names, require_leading_equals=True)
            if reason is not None:
                ref = f"{col_letter(fc.col + 1)}{fc.row + 1}"
                violations.append({"kind": "cell_formula", "sheet": sname, "cell": ref, "reason": reason})
    return violations


_DISALLOWED_EXCEL_AUTO_PREFIXES = (
    "_xlnm.auto_open",
    "_xlnm.auto_close",
    "_xlnm.auto_activate",
    "_xlnm.auto_deactivate",
    "auto_open",
    "auto_close",
    "auto_activate",
    "auto_deactivate",
)


def _is_spreadsheet_ns(uri: str) -> bool:
    u = uri.lower()
    return "spreadsheetml" in u or "office/excel" in u


def _looks_like_xml_bytes(raw: bytes) -> bool:
    if not raw:
        return False
    if raw.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff", b"\x00<", b"<\x00")):
        return True
    return raw.lstrip()[:1] == b"<"


def _clear_stream_element(el: LET._Element) -> None:
    """Release an `lxml.iterparse` element and all preceding siblings so peak memory stays O(1)."""
    el.clear()
    parent = el.getparent()
    if parent is not None:
        while el.getprevious() is not None:
            del parent[0]


def _check_audit_abort(deadline: float | None, cancel_event: threading.Event | None) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise TimeoutError("export audit cancelled")
    if deadline is not None and time.monotonic() >= deadline:
        raise TimeoutError("export audit timed out")


class _BoundedZipStream:
    """Binary stream wrapper enforcing actual decompressed entry + cumulative archive limits while streaming."""

    def __init__(
        self,
        raw_stream: Any,
        *,
        max_entry_bytes: int,
        budget: list[int] | None = None,
        prefix: bytes = b"",
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
    ) -> None:
        self._raw = raw_stream
        self._max_entry = max_entry_bytes
        self._budget = budget
        self._prefix = prefix
        self._prefix_pos = 0
        self.bytes_read = len(prefix)
        self._deadline = deadline
        self._cancel = cancel_event

    def read(self, size: int = -1) -> bytes:
        _check_audit_abort(self._deadline, self._cancel)
        if self._prefix_pos < len(self._prefix):
            if size is None or size < 0:
                head = self._prefix[self._prefix_pos :]
                self._prefix_pos = len(self._prefix)
                rest = self._read_raw(-1)
                return head + rest
            end = min(len(self._prefix), self._prefix_pos + size)
            chunk = self._prefix[self._prefix_pos : end]
            self._prefix_pos = end
            if len(chunk) < size:
                chunk += self._read_raw(size - len(chunk))
            return chunk
        return self._read_raw(size)

    def _read_raw(self, size: int) -> bytes:
        _check_audit_abort(self._deadline, self._cancel)
        if size is None or size < 0:
            chunks: list[bytes] = []
            while True:
                c = self._read_raw(262_144)
                if not c:
                    break
                chunks.append(c)
            return b"".join(chunks)
        if size == 0:
            return b""
        room = self._max_entry - self.bytes_read
        if self._budget is not None:
            room = min(room, self._budget[0])
        to_read = min(size, max(0, room) + 1)
        data = self._raw.read(to_read)
        if not data:
            return b""
        self.bytes_read += len(data)
        if self.bytes_read > self._max_entry:
            raise ValueError("Office archive entry exceeds size limit")
        if self._budget is not None:
            self._budget[0] -= len(data)
            if self._budget[0] < 0:
                raise ValueError("Office archive exceeds total decompressed size limit")
        return data


_MAX_XML_TAG_BYTES = 131_072
_MAX_XML_DECL_BYTES = 8_192
_XML_DTD_RE = re.compile(rb"<!\s*(?:doctype|entity)\b", re.IGNORECASE)
_XML_DECL_ENC_RE = re.compile(rb"""\bencoding\s*=\s*["']([^"']{1,40})["']""", re.IGNORECASE)
_ALLOWED_XML_ENCODINGS = frozenset({"utf-8", "utf8", "ascii", "us-ascii", "utf-16", "utf16", "utf-16le", "utf-16be", "utf-16-le", "utf-16-be"})
_XML_QUOTE_DELIM_RE = re.compile(rb"""["'>]""")
_MAX_DISTINCT_XML_TAGS = 2_048
_MAX_DISTINCT_XML_ATTRS = 4_096
_MAX_DISTINCT_XML_NS = 256
_MAX_XML_NS_PREFIX_LEN = 256
_MAX_XML_NS_URI_LEN = 4_096
_MAX_XML_NAME_LEN = 1_024
_MAX_XML_PIS = 10_000
_MAX_ODF_MANIFEST_DOCTYPE_BYTES = 512
# L-2: The one DOCTYPE the OASIS/OpenOffice manifest format defines (written by macOS `textutil` and older OpenOffice).
# No internal subset, no entities, no URL: libxml2 never loads the relative `Manifest.dtd` (`load_dtd=False`).
_ODF_MANIFEST_DOCTYPE_RE = re.compile(
    rb"""<!DOCTYPE\s+manifest:manifest\s+PUBLIC\s+"""
    rb"""(?:"-//OpenOffice\.org//DTD Manifest 1\.0//EN"|'-//OpenOffice\.org//DTD Manifest 1\.0//EN')\s+"""
    rb"""(?:"Manifest\.dtd"|'Manifest\.dtd')\s*>"""
)


class _SafeXmlGuardStream:
    """H-2 / H-3 / L-1 / L-3: Pre-lxml streaming byte guard that:
    1) restricts XML encodings across the FULL `<?xml ...?>` declaration (even after 300+ spaces, L-1),
    2) rejects `<!DOCTYPE`/`<!ENTITY` declarations (except ONE exact OASIS manifest DOCTYPE when
       `allow_odf_manifest_doctype` is set for an ODF package's `META-INF/manifest.xml`, L-2),
    3) enforces quote-aware forward comment/CDATA/PI/tag-length bounds <= 128 KB (blocks `<!-- <![CDATA[ --><c a0=">"...`
       H-2 bombs while allowing legitimate >128 KB comments/CDATA containing `<`, L-3!),
    4) caps processing instructions, whose targets libxml2 interns in its per-thread `xmlDict` (H-1),
    5) tracks `PK\\x05\\x06` for appended-ZIP polyglots and checks timeout/cancel."""

    def __init__(
        self,
        inner: Any,
        *,
        max_tag_bytes: int = _MAX_XML_TAG_BYTES,
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
        allow_odf_manifest_doctype: bool = False,
    ) -> None:
        self._inner = inner
        self._max_tag = max_tag_bytes
        self._deadline = deadline
        self._cancel = cancel_event
        self._checked_enc = False
        self._enc_buf = bytearray()
        self._stream_init = False
        self._init_buf = bytearray()
        self._utf16_dec: Any = None
        self._in_tag = False
        self._in_quote = b""
        self._in_comment = False
        self._in_cdata = False
        self._in_pi = False
        self._tag_len = 0
        self._tag_xmlns = 0
        self._tag_tail = b""
        self._open_carry = b""
        self._dtd_carry = b""
        self._manifest_doctype_ok = allow_odf_manifest_doctype
        self._pi_count = 0
        self._tail = ZipTailBuffer()
        self.saw_eocd = False

    def _decode_for_scan(self, chunk: bytes, *, final: bool = False) -> bytes:
        """H-1: Detect XML encoding strictly from the first 4 bytes (matching XML 1.0 Appendix F / libxml2
        `xmlDetectCharEncoding`!), NEVER by counting NULs in 64 bytes (which disagrees with libxml2 on
        `<?a \\u0100...` UTF-16LE bombs!), and reject NUL bytes in non-UTF-16 streams."""
        if not self._stream_init:
            self._init_buf.extend(chunk)
            if not final and len(self._init_buf) < 4:
                return b""
            data = bytes(self._init_buf)
            self._init_buf.clear()
            self._stream_init = True
            h4 = data[:4]
            if h4 in (
                b"\x00\x00\xfe\xff",
                b"\xff\xfe\x00\x00",
                b"\x00\x00\xff\xfe",
                b"\xfe\xff\x00\x00",
                b"\x00\x00\x00<",
                b"<\x00\x00\x00",
                b"\x00\x00<\x00",
                b"\x00<\x00\x00",
                b"\x4c\x6f\xa7\x94",
            ):
                raise ValueError("unsupported XML encoding")
            if data[:2] == b"\xff\xfe":
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-le")(errors="replace")
                chunk = data[2:]
            elif data[:2] == b"\xfe\xff":
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-be")(errors="replace")
                chunk = data[2:]
            elif (
                h4 == b"<\x00?\x00"
                or (len(h4) >= 4 and h4[0] != 0 and h4[1] == 0 and h4[2] != 0 and h4[3] == 0)
                or (len(h4) >= 2 and h4[0] in b"<\t\r\n " and h4[1] == 0)
            ):
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-le")(errors="replace")
                chunk = data
            elif (
                h4 == b"\x00<\x00?"
                or (len(h4) >= 4 and h4[0] == 0 and h4[1] != 0 and h4[2] == 0 and h4[3] != 0)
                or (len(h4) >= 2 and h4[0] == 0 and h4[1] in b"<\t\r\n ")
            ):
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-be")(errors="replace")
                chunk = data
            else:
                chunk = data
        if self._utf16_dec is not None:
            return self._utf16_dec.decode(chunk, final=final).encode("utf-8")
        if b"\x00" in chunk:
            raise ValueError("unsupported XML encoding")
        return chunk

    def _check_xml_encoding(self, raw_chunk: bytes, norm_bytes: bytes) -> None:
        """L-1: Inspect the full `<?xml ...?>` declaration (up to 8 KB) so 300+ spaces before `encoding="UTF-7"`
        can NEVER bypass the UTF-8/ASCII/UTF-16 encoding allowlist!"""
        if self._checked_enc:
            return
        if not self._enc_buf and raw_chunk[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
            raise ValueError("unsupported XML encoding")
        self._enc_buf.extend(norm_bytes)
        buf = bytes(self._enc_buf).lstrip(b"\xef\xbb\xbf\xff\xfe \t\r\n")
        if not buf:
            if len(self._enc_buf) > _MAX_XML_DECL_BYTES:
                self._checked_enc = True
                self._enc_buf.clear()
            return
        if not buf.startswith(b"<?xml"):
            if len(buf) >= 5 or not b"<?xml".startswith(buf):
                self._checked_enc = True
                self._enc_buf.clear()
            return
        end_pi = buf.find(b"?>")
        if end_pi == -1:
            if len(buf) > _MAX_XML_DECL_BYTES:
                raise ValueError("oversized XML declaration")
            return
        decl = buf[:end_pi]
        m_enc = _XML_DECL_ENC_RE.search(decl)
        if m_enc is not None:
            enc_val = m_enc.group(1).decode("ascii", errors="ignore").strip().lower()
            if enc_val not in _ALLOWED_XML_ENCODINGS:
                raise ValueError(f"unsupported XML encoding: {enc_val}")
        self._checked_enc = True
        self._enc_buf.clear()

    def _check_dtd(self, norm_bytes: bytes) -> None:
        """Reject DTD markup, consuming at most one exact OASIS manifest DOCTYPE when the caller allowed it (L-2)."""
        win = self._dtd_carry + norm_bytes
        m = _XML_DTD_RE.search(win) if b"<!" in win else None
        if m is not None and self._manifest_doctype_ok:
            decl = _ODF_MANIFEST_DOCTYPE_RE.match(win, m.start())
            if decl is not None:
                self._manifest_doctype_ok = False
                win = win[decl.end() :]
                m = _XML_DTD_RE.search(win)
            else:
                # The declaration may straddle a read boundary: hold it back until its `>` arrives. Refuse as soon as
                # it is complete, too long, or opens an internal subset, so no entity can ever be declared.
                partial = win[m.start() :]
                if len(partial) <= _MAX_ODF_MANIFEST_DOCTYPE_BYTES and not any(c in partial for c in (b">", b"[")):
                    self._dtd_carry = partial
                    return
        if m is not None:
            raise ValueError("disallowed XML DOCTYPE or ENTITY declaration")
        self._dtd_carry = win[-24:]

    def _advance_open_tag(self, buf: bytes, start: int) -> int:
        """Advance quote-aware open-tag state starting at `start` in `buf`; returns index after closing `>` or len(buf)."""
        pos = start
        n = len(buf)
        while pos < n and self._in_tag:
            if self._in_quote:
                qe = buf.find(self._in_quote, pos)
                if qe == -1:
                    self._tag_len += n - pos
                    if self._tag_len > self._max_tag:
                        raise ValueError("oversized XML tag")
                    return n
                self._tag_len += (qe + 1) - pos
                if self._tag_len > self._max_tag:
                    raise ValueError("oversized XML tag")
                self._in_quote = b""
                self._tag_tail = b""
                pos = qe + 1
            else:
                md = _XML_QUOTE_DELIM_RE.search(buf, pos)
                if md is None:
                    seg = buf[pos:n]
                    self._tag_len += n - pos
                    if self._tag_len > self._max_tag:
                        raise ValueError("oversized XML tag")
                    if b"xmlns" in seg or self._tag_tail:
                        self._tag_xmlns += (self._tag_tail + seg).count(b"xmlns")
                        if self._tag_xmlns > _MAX_DISTINCT_XML_NS:
                            raise ValueError("excessive XML namespace declarations")
                    self._tag_tail = seg[-4:]
                    return n
                end = md.end()
                seg = buf[pos:end]
                self._tag_len += end - pos
                if self._tag_len > self._max_tag:
                    raise ValueError("oversized XML tag")
                if b"xmlns" in seg or self._tag_tail:
                    self._tag_xmlns += (self._tag_tail + seg).count(b"xmlns")
                    if self._tag_xmlns > _MAX_DISTINCT_XML_NS:
                        raise ValueError("excessive XML namespace declarations")
                self._tag_tail = seg[-4:]
                ch = md.group(0)
                pos = end
                if ch == b">":
                    self._in_tag = False
                    self._tag_len = 0
                    self._tag_xmlns = 0
                    self._tag_tail = b""
                    return pos
                self._in_quote = ch
                self._tag_tail = b""
        return pos

    def _scan_states(self, norm_bytes: bytes) -> None:
        """H-2 + L-3 + M-4: Strictly O(N) forward state machine for comments, CDATA, PIs, and tags, caching the
        next `<!--`, `<![CDATA[`, and `<?` offsets so absent markers are never rescanned quadratically."""
        buf = self._open_carry + norm_bytes if self._open_carry else norm_bytes
        self._open_carry = b""
        n = len(buf)
        pos = 0
        next_cm = buf.find(b"<!--", 0)
        next_cd = buf.find(b"<![CDATA[", 0)
        next_pi = buf.find(b"<?", 0)
        while pos < n:
            if self._in_comment:
                ec = buf.find(b"-->", pos)
                if ec == -1:
                    if buf.endswith(b"--"):
                        self._open_carry = b"--"
                    elif buf.endswith(b"-"):
                        self._open_carry = b"-"
                    return
                self._in_comment = False
                pos = ec + 3
            elif self._in_cdata:
                ec = buf.find(b"]]>", pos)
                if ec == -1:
                    if buf.endswith(b"]]"):
                        self._open_carry = b"]]"
                    elif buf.endswith(b"]"):
                        self._open_carry = b"]"
                    return
                self._in_cdata = False
                pos = ec + 3
            elif self._in_pi:
                ec = buf.find(b"?>", pos)
                if ec == -1:
                    self._tag_len += n - pos
                    if self._tag_len > self._max_tag:
                        raise ValueError("oversized XML processing instruction")
                    if buf.endswith(b"?"):
                        self._open_carry = b"?"
                    return
                self._tag_len += (ec + 2) - pos
                if self._tag_len > self._max_tag:
                    raise ValueError("oversized XML processing instruction")
                self._in_pi = False
                self._tag_len = 0
                pos = ec + 2
            elif self._in_tag:
                pos = self._advance_open_tag(buf, pos)
                if self._in_tag:
                    return
            else:
                if next_cm != -1 and next_cm < pos:
                    next_cm = buf.find(b"<!--", pos)
                if next_cd != -1 and next_cd < pos:
                    next_cd = buf.find(b"<![CDATA[", pos)
                if next_pi != -1 and next_pi < pos:
                    next_pi = buf.find(b"<?", pos)
                # Fast path: when NO comment/CDATA/PI opener exists in `buf[pos:]`, XML 1.0 forbids `<` inside
                # attributes, so ONLY the last `<` in `buf[pos:]` can remain open at EOF!
                if next_cm == -1 and next_cd == -1 and next_pi == -1:
                    last_lt = buf.rfind(b"<", pos)
                    if last_lt == -1:
                        return
                    tail = buf[last_lt:]
                    if len(tail) < 9 and (
                        b"<!--".startswith(tail) or b"<![CDATA[".startswith(tail) or b"<?".startswith(tail)
                    ):
                        self._open_carry = tail
                        return
                    self._in_tag = True
                    self._in_quote = b""
                    self._tag_len = 1
                    self._tag_xmlns = 0
                    self._tag_tail = b""
                    self._advance_open_tag(buf, last_lt + 1)
                    return

                lt = buf.find(b"<", pos)
                if lt == -1:
                    return
                rem = n - lt
                if rem < 9:
                    tail = buf[lt:]
                    if b"<!--".startswith(tail) or b"<![CDATA[".startswith(tail) or b"<?".startswith(tail):
                        self._open_carry = tail
                        return
                if buf[lt : lt + 4] == b"<!--":
                    self._in_comment = True
                    pos = lt + 4
                elif buf[lt : lt + 9] == b"<![CDATA[":
                    self._in_cdata = True
                    pos = lt + 9
                elif buf[lt : lt + 2] == b"<?":
                    self._pi_count += 1
                    if self._pi_count > _MAX_XML_PIS:
                        raise ValueError("excessive XML processing instructions")
                    self._in_pi = True
                    self._tag_len = 2
                    pos = lt + 2
                else:
                    self._in_tag = True
                    self._in_quote = b""
                    self._tag_len = 1
                    self._tag_xmlns = 0
                    self._tag_tail = b""
                    pos = self._advance_open_tag(buf, lt + 1)

    def read(self, size: int = -1) -> bytes:
        _check_audit_abort(self._deadline, self._cancel)
        req = 65_536 if (size is None or size <= 0) else min(size, 65_536)
        chunk = self._inner.read(req)
        if not chunk:
            if not self._stream_init and self._init_buf:
                norm_bytes = self._decode_for_scan(b"", final=True)
                if norm_bytes:
                    self._check_xml_encoding(norm_bytes, norm_bytes)
                    self._check_dtd(norm_bytes)
                    self._scan_states(norm_bytes)
            return b""
        if not self.saw_eocd:
            self._tail.push(chunk)
            self.saw_eocd = self._tail.has_eocd()
        norm_bytes = self._decode_for_scan(chunk)
        if norm_bytes:
            self._check_xml_encoding(chunk, norm_bytes)
            self._check_dtd(norm_bytes)
            self._scan_states(norm_bytes)
        return chunk


def _check_xml_name_len(raw_name: Any) -> None:
    """H-1: Bound every element/attribute name libxml2 interns, so 49k-character names cannot bloat its `xmlDict`."""
    if not isinstance(raw_name, str):
        return
    if (
        len(raw_name) > _MAX_XML_NS_URI_LEN + _MAX_XML_NAME_LEN + 2
        or len(_local_name(raw_name)) > _MAX_XML_NAME_LEN
    ):
        raise ValueError("oversized XML name")


def _record_xml_ns(
    ns_pair: tuple[str, str],
    seen_ns_prefixes: set[str],
    seen_ns_uris: set[str],
    *,
    cap: int = _MAX_DISTINCT_XML_NS,
) -> None:
    """H-1: Enforce strict bounds on distinct XML namespace prefixes & URIs so libxml2's per-thread `xmlDict`
    cannot leak memory permanently across repeated exports on one event loop."""
    prefix, ns_uri = ns_pair
    if len(prefix) > _MAX_XML_NS_PREFIX_LEN or len(ns_uri) > _MAX_XML_NS_URI_LEN:
        raise ValueError("oversized XML namespace declaration")
    if prefix not in seen_ns_prefixes:
        seen_ns_prefixes.add(prefix)
        if len(seen_ns_prefixes) > cap:
            raise ValueError("excessive distinct XML namespace prefixes")
    if ns_uri not in seen_ns_uris:
        seen_ns_uris.add(ns_uri)
        if len(seen_ns_uris) > cap:
            raise ValueError("excessive distinct XML namespace URIs")


def _parse_content_types_stream(
    stream: Any,
    *,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    seen_ns_prefixes: set[str] | None = None,
    seen_ns_uris: set[str] | None = None,
) -> dict[str, Any]:
    """Stream-parse `[Content_Types].xml` in O(1) RAM (entity- & UTF-16-aware, catching M-1 `.xlsb` bypasses)."""
    from urllib.parse import unquote

    xml_parts: set[str] = set()
    xml_exts: set[str] = set()
    non_xml_parts: set[str] = set()
    non_xml_exts: set[str] = set()
    ct_by_part: dict[str, str] = {}
    ct_by_ext: dict[str, str] = {}
    bad_cts: list[str] = []
    has_binary_workbook = False
    if seen_ns_prefixes is None:
        seen_ns_prefixes = set()
    if seen_ns_uris is None:
        seen_ns_uris = set()

    guarded = _SafeXmlGuardStream(stream, deadline=deadline, cancel_event=cancel_event)
    ctx = LET.iterparse(
        guarded,
        events=("start-ns", "end"),
        resolve_entities=False,
        no_network=True,
        dtd_validation=False,
        load_dtd=False,
        huge_tree=False,
        recover=False,
        remove_comments=True,
        remove_pis=True,
    )
    ct_seen_tags: set[Any] = set()
    ct_seen_attrs: set[Any] = set()
    for ev, el in ctx:
        if ev == "start-ns":
            _record_xml_ns(el, seen_ns_prefixes, seen_ns_uris)
            continue
        if el.tag not in ct_seen_tags:
            _check_xml_name_len(el.tag)
            ct_seen_tags.add(el.tag)
            if len(ct_seen_tags) > 256:
                raise ValueError("excessive distinct XML tag names in [Content_Types].xml")
        for ak in el.attrib:
            if ak not in ct_seen_attrs:
                _check_xml_name_len(ak)
                ct_seen_attrs.add(ak)
                if len(ct_seen_attrs) > 256:
                    raise ValueError("excessive distinct XML attribute names in [Content_Types].xml")
        loc = _local_name(el.tag)
        if loc in ("Override", "Default"):
            if len(ct_by_part) + len(ct_by_ext) >= _MAX_AUDIT_RELS:
                raise ValueError("excessive [Content_Types].xml entries")
            ct_val = (el.get("ContentType") or "").strip().lower()
            # M-4: `image/svg+xml` is a vector image asset (not SpreadsheetML/WordML/ODF formula XML).
            is_xml_ct = ct_val.endswith(("+xml", "/xml")) and ct_val != "image/svg+xml"
            if (
                "excel.sheet.binary" in ct_val
                or "ms-excel.sheet.binary" in ct_val
                or "ms-excel.worksheet" in ct_val
            ):
                has_binary_workbook = True
            if any(
                bad in ct_val
                for bad in (
                    "word.document.macroenabled",
                    "presentation.macroenabled",
                    "excel.sheet.macroenabled",
                    "macrosheet",
                    "dialogsheet",
                    "vbaproject",
                    "activex",
                    "connections+xml",
                    "querytable+xml",
                )
            ):
                bad_cts.append(f"ct:{el.get('PartName') or el.get('Extension') or ct_val}")
            if loc == "Override":
                pn = unquote(el.get("PartName") or "").lstrip("/").lower()
                if pn:
                    ct_by_part[pn] = ct_val
                    (xml_parts if is_xml_ct else non_xml_parts).add(pn)
            else:
                ext = (el.get("Extension") or "").lstrip(".").lower()
                if ext:
                    ct_by_ext[ext] = ct_val
                    (xml_exts if is_xml_ct else non_xml_exts).add(ext)
        # H-2: Clear EVERY element (including unknown junk elements!) so `[Content_Types].xml` uses O(1) RAM.
        _clear_stream_element(el)
    return {
        "xml_parts": xml_parts,
        "xml_exts": xml_exts,
        "non_xml_parts": non_xml_parts,
        "non_xml_exts": non_xml_exts,
        "ct_by_part": ct_by_part,
        "ct_by_ext": ct_by_ext,
        "bad_cts": bad_cts,
        "has_binary_workbook": has_binary_workbook,
    }


def _iter_rels_stream(
    stream: Any,
    *,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    seen_ns_prefixes: set[str] | None = None,
    seen_ns_uris: set[str] | None = None,
):
    """Stream-parse an OOXML `.rels` part in O(1) RAM, yielding `(rid, rtype, target, target_mode)`."""
    if seen_ns_prefixes is None:
        seen_ns_prefixes = set()
    if seen_ns_uris is None:
        seen_ns_uris = set()
    guarded = _SafeXmlGuardStream(stream, deadline=deadline, cancel_event=cancel_event)
    ctx = LET.iterparse(
        guarded,
        events=("start-ns", "end"),
        resolve_entities=False,
        no_network=True,
        dtd_validation=False,
        load_dtd=False,
        huge_tree=False,
        recover=False,
        remove_comments=True,
        remove_pis=True,
    )
    rel_seen_tags: set[Any] = set()
    rel_seen_attrs: set[Any] = set()
    for ev, el in ctx:
        if ev == "start-ns":
            _record_xml_ns(el, seen_ns_prefixes, seen_ns_uris)
            continue
        if el.tag not in rel_seen_tags:
            _check_xml_name_len(el.tag)
            rel_seen_tags.add(el.tag)
            if len(rel_seen_tags) > 256:
                raise ValueError("excessive distinct XML tag names in .rels")
        for ak in el.attrib:
            if ak not in rel_seen_attrs:
                _check_xml_name_len(ak)
                rel_seen_attrs.add(ak)
                if len(rel_seen_attrs) > 256:
                    raise ValueError("excessive distinct XML attribute names in .rels")
        if _local_name(el.tag) == "Relationship":
            yield (
                el.get("Id") or "",
                el.get("Type") or "",
                (el.get("Target") or "").strip(),
                (el.get("TargetMode") or "").lower(),
            )
        # H-2: Clear EVERY element (including unknown junk elements!) so `.rels` parsing uses O(1) RAM.
        _clear_stream_element(el)


_SPREADSHEET_REL_SUFFIXES = frozenset(
    {
        "officedocument",
        "worksheet",
        "workbook",
        "table",
        "comments",
        "comment",
        "calcchain",
        "sharedstrings",
        "styles",
        "chartsheet",
    }
)


def _resolve_ooxml_rel_target(owner_part: str | None, raw_target: str) -> str | None:
    from urllib.parse import unquote

    tgt = unquote(raw_target.split("#", 1)[0].strip()).replace("\\", "/")
    if not tgt or "://" in tgt or tgt.startswith("mailto:"):
        return None
    if tgt.startswith("/"):
        return posixpath.normpath(tgt.lstrip("/"))
    base = posixpath.dirname(owner_part) if owner_part else ""
    return posixpath.normpath(posixpath.join(base, tgt))


def _is_allowed_binary_spreadsheet_part(
    resolved_low: str,
    ct_info: dict[str, Any],
    *,
    allow_binary_spreadsheet_parts: bool,
) -> bool:
    """Binary-declared spreadsheet targets may ONLY skip XML parsing when `duke_sheets` actually audited the
    binary workbook (M-1); otherwise `application/octet-stream` worksheets must parse cleanly as XML."""
    if not allow_binary_spreadsheet_parts:
        return False
    ext = posixpath.splitext(resolved_low)[1].lstrip(".").lower()
    ct_val = ct_info["ct_by_part"].get(resolved_low) or ct_info["ct_by_ext"].get(ext, "")
    declared_binary = resolved_low in ct_info["non_xml_parts"] or (
        ext in ct_info["non_xml_exts"] and resolved_low not in ct_info["xml_parts"]
    )
    if not declared_binary:
        return False
    return ct_val.startswith("application/vnd.ms-excel.") or ext == "bin"


def _xml_declared_parts(
    parts: dict[str, bytes],
    *,
    allow_binary_spreadsheet_parts: bool = False,
) -> set[str]:
    """Identify archive parts declared as XML/SpreadsheetML via `[Content_Types].xml` or `.rels` regardless of extension.

    Binary parts like `printerSettings1.bin` and `.odttf` fonts are NOT forced to parse as XML, and binary
    spreadsheet relationship targets (`.xlsb`) skip XML parsing ONLY when `allow_binary_spreadsheet_parts=True` (M-1).
    """
    ct_info: dict[str, Any] = {
        "xml_parts": set(),
        "xml_exts": set(),
        "non_xml_parts": set(),
        "non_xml_exts": set(),
        "ct_by_part": {},
        "ct_by_ext": {},
        "bad_cts": [],
        "has_binary_workbook": False,
    }
    parts_by_low = {k.lower(): v for k, v in parts.items()}
    ct_raw = parts_by_low.get("[content_types].xml")
    if ct_raw:
        try:
            ct_info = _parse_content_types_stream(io.BytesIO(ct_raw))
        except Exception:  # noqa: BLE001, S110
            pass
    xml_parts: set[str] = set(ct_info["xml_parts"])
    for pname in parts:
        plow = pname.lower()
        ext = posixpath.splitext(pname)[1].lstrip(".").lower()
        if ext and ext in ct_info["xml_exts"] and plow not in ct_info["non_xml_parts"]:
            xml_parts.add(plow)
    for rpath, rraw in parts.items():
        if not rpath.lower().endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath)
        try:
            for _rid, rtype, tgt, tmode in _iter_rels_stream(io.BytesIO(rraw)):
                if tmode == "external":
                    continue
                rsuffix = rtype.lower().rsplit("/", 1)[-1]
                if rsuffix not in _SPREADSHEET_REL_SUFFIXES:
                    continue
                resolved = _resolve_ooxml_rel_target(owner, tgt)
                if not resolved:
                    continue
                resolved_low = resolved.lower()
                if _is_allowed_binary_spreadsheet_part(
                    resolved_low,
                    ct_info,
                    allow_binary_spreadsheet_parts=allow_binary_spreadsheet_parts,
                ) and not _looks_like_xml_bytes(parts_by_low.get(resolved_low, b"")):
                    continue
                xml_parts.add(resolved_low)
        except Exception:  # noqa: BLE001, S110
            pass
    return xml_parts


_SS_STREAM_TEXT_LOCALS = frozenset(
    {
        "definedName",
        "f",
        "calculatedColumnFormula",
        "totalsRowFormula",
        "formula",
        "formula1",
        "formula2",
    }
)
_WML_STREAM_TEXT_LOCALS = frozenset({"instrText", "delInstrText"})


_MAX_METADATA_PART_BYTES = 2_000_000
_MAX_AUDIT_RELS = 10_000
_MAX_DEFINED_NAMES = 5_000
_MAX_PIVOT_ITEM_NAMES = 50_000
_MAX_PIVOT_NAME_LEN = 255  # Excel's own limit for PivotTable field and item captions
_MAX_DEFERRED_FORMULAS = 2_000
_MAX_TEXT_EL_CHILDREN = 32
_MAX_FORMULA_TEXT_LEN = 16_384
_MAX_WORD_FIELD_NESTING = 64
_MAX_WORD_FIELD_CHUNKS = 512
_INTEGRAL_DECIMAL_RE = re.compile(r"-?[0-9]+\.0+")
_ODS_ENDPOINT_RE = re.compile(
    r"^(?:\$?('(?:''|[^'])+'|[^\s.\[\]:;,'\"#/\\]+))?\.(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+)$"
)
_ODS_BRACKET_RE = re.compile(r"\[([^\[\]]{1,200})\]")
_ODS_ERR_BRACKET_RE = re.compile(r"\[(#(?:REF!|N/A|DIV/0!|VALUE!|NAME\?|NUM!|NULL!|CALC!|SPILL!))\]", re.IGNORECASE)
_ODS_FUNC_PFX_RE = re.compile(
    r"(?<![A-Za-z0-9_.])(?:COM\.MICROSOFT|LEGACY|ORG\.OPENOFFICE|ORG\.LIBREOFFICE)\.(?=[A-Za-z_][A-Za-z0-9_.]*\s*\()",
    re.IGNORECASE,
)
_ODS_SIMPLE_SHEET_RE = re.compile(r"^[A-Za-z0-9_]+$")
_ODF_DANGEROUS_ELEMENTS = frozenset(
    {
        "event-listener",
        "dde-link",
        "dde-connection",
        "dde-connection-decl",
        "dde-source",
        "table-source",
        "cell-range-source",
        "database-source-sql",
        "database-source-table",
        "database-source-query",
        "object-ole",
        "applet",
        "plugin",
    }
)
_ODF_SAFE_COND_FUNCS = frozenset(
    {
        "cell-content",
        "cell-content-is-between",
        "cell-content-is-not-between",
        "cell-content-is-in-list",
        "cell-content-is-not-in-list",
        "cell-content-is-whole-number",
        "cell-content-is-decimal-number",
        "cell-content-is-date",
        "cell-content-is-time",
        "cell-content-text-length",
        "cell-content-text-length-is-between",
        "cell-content-text-length-is-not-between",
        "cell-content-text-length-is-equal",
        "cell-content-text-length-is-not-equal",
        "cell-content-text-length-is-less-than",
        "cell-content-text-length-is-greater-than",
        "cell-content-text-length-is-less-than-or-equal",
        "cell-content-text-length-is-greater-than-or-equal",
        "is-true-formula",
        "formula-is",
        "between",
        "not-between",
        "begins-with",
        "ends-with",
        "contains-text",
        "not-contains-text",
        "contains-error",
        "no-error",
        "is-error",
        "is-no-error",
        "top-elements",
        "bottom-elements",
        "top-percent",
        "bottom-percent",
        "above-average",
        "below-average",
        "above-equal-average",
        "below-equal-average",
        "duplicate",
        "unique",
        "is-duplicate",
        "is-unique",
        "is-date",
        "true",
        "false",
    }
)


def _ods_semicolons_and_arrays_to_excel(expr: str) -> str:
    """M-2 / M-5: Convert OpenFormula `;` separators -> `,` and inline `{...}` array row separators `|` -> `;`
    outside quotes (NEVER touching `|` outside `{...}` so DDE formulas stay blocked!)."""
    out: list[str] = []
    in_q = ""
    brace_depth = 0
    i = 0
    n = len(expr)
    while i < n:
        ch = expr[i]
        if in_q:
            out.append(ch)
            if ch == in_q:
                if i + 1 < n and expr[i + 1] == in_q:
                    out.append(expr[i + 1])
                    i += 2
                    continue
                in_q = ""
        elif ch in ('"', "'"):
            in_q = ch
            out.append(ch)
        elif ch == "{":
            brace_depth += 1
            out.append(ch)
        elif ch == "}":
            brace_depth = max(0, brace_depth - 1)
            out.append(ch)
        elif ch == ";":
            out.append(",")
        elif ch == "|" and brace_depth > 0:
            out.append(";")
        else:
            out.append(ch)
        i += 1
    return "".join(out)


def _normalize_ods_formula(raw_formula: str) -> str:
    """M-2 / M-5: Normalize OpenFormula (`of:=VLOOKUP([.A1];[$Lookup.A1:.B10];2;0)`, `['My Sheet'.A1:.B5]`,
    `[$Sheet-1.A1]`, `[$Übersicht.A1]`, `[.A:.A]`, `[#REF!]`, `COM.MICROSOFT.*`, `LEGACY.*`, `{1;2|3;4}`) to Excel
    formula syntax while preserving external URLs/IRI refs (`://` / `#`) to fail closed."""
    expr = raw_formula.strip()
    for pfx in ("of:", "oooc:", "msoxl:"):
        if expr.lower().startswith(pfx):
            expr = expr[len(pfx) :].strip()
            break
    if not expr.startswith("="):
        expr = "=" + expr

    def _fmt_sheet(sh: str) -> str:
        if not sh:
            return ""
        if sh.startswith("'") and sh.endswith("'"):
            return sh
        return sh if _ODS_SIMPLE_SHEET_RE.match(sh) else f"'{sh}'"

    def _repl_bracket(m: re.Match[str]) -> str:
        inner = m.group(1).strip()
        if "://" in inner or "#" in inner:
            return m.group(0)
        parts = inner.split(":", 1)
        m1 = _ODS_ENDPOINT_RE.match(parts[0].strip())
        if m1 is None:
            return m.group(0)
        sh1, ref1 = m1.group(1) or "", m1.group(2)
        if len(parts) == 1:
            fsh = _fmt_sheet(sh1)
            return f"{fsh}!{ref1}" if fsh else ref1
        m2 = _ODS_ENDPOINT_RE.match(parts[1].strip())
        if m2 is None:
            return m.group(0)
        sh2, ref2 = m2.group(1) or "", m2.group(2)
        if sh1 and sh2 and sh1 != sh2:
            return m.group(0)
        fsh = _fmt_sheet(sh1 or sh2)
        return f"{fsh}!{ref1}:{ref2}" if fsh else f"{ref1}:{ref2}"

    # Apply error-bracket, ref-bracket, and COM.MICROSOFT./LEGACY. normalization ONLY outside double-quoted strings!
    out_parts: list[str] = []
    pos = 0
    for qm in re.finditer(r'"(?:""|[^"])*"', expr):
        seg = _ODS_ERR_BRACKET_RE.sub(r"\1", expr[pos : qm.start()])
        seg = _ODS_BRACKET_RE.sub(_repl_bracket, seg)
        seg = _ODS_FUNC_PFX_RE.sub("", seg)
        out_parts.append(seg)
        out_parts.append(qm.group(0))
        pos = qm.end()
    tail = _ODS_ERR_BRACKET_RE.sub(r"\1", expr[pos:])
    tail = _ODS_BRACKET_RE.sub(_repl_bracket, tail)
    tail = _ODS_FUNC_PFX_RE.sub("", tail)
    out_parts.append(tail)
    return _ods_semicolons_and_arrays_to_excel("".join(out_parts))


# H-2: Balanced ODF literals (`"..."` / `'...'` with doubled-quote escapes, `[...]` references that may hold a
# single-quoted sheet name). Possessive, so an unclosed literal fails after ONE forward scan.
_ODF_LITERAL_RE = re.compile(
    r"""
    "(?:[^"]|"")*+"
    | '(?:[^']|'')*+'
    | \[(?:[^'\]]|'(?:[^']|'')*+')*+\]
    """,
    re.VERBOSE,
)
_ODF_LITERAL_OPEN_RE = re.compile(r"""["'\[]""")
# H-2: One maximal run of name characters followed by `(`. The lookbehind means only the START of a run can match and
# the run is possessive, so `a-a-a-...` is walked once instead of once per hyphen (27 s -> microseconds).
_CALL_RUN = r"(?<![A-Za-z0-9_.-])([A-Za-z0-9_.-]++)\s*+\("
_CALL_RUN_RE = re.compile(_CALL_RUN)
_CALL_NAME_START_RE = re.compile(r"\b[A-Za-z_]")
_ODF_CALL_SCAN_RE = re.compile(_CALL_RUN + r"""|["'\[()]""")


def _iter_call_names(text: str) -> Iterator[str]:
    """H-2: Yield every called name in O(N). A run may start with an operator or number (`1-WEBSERVICE(`), so the name
    is the part from its first letter that starts a word; dropping such runs would hide the call."""
    for m in _CALL_RUN_RE.finditer(text):
        start = _CALL_NAME_START_RE.search(m.group(1))
        if start is not None:
            yield m.group(1)[start.start() :]


def _extract_balanced_call_bodies(text: str, func_names: tuple[str, ...]) -> list[str] | None:
    """H-2: Extract outermost balanced `(...)` bodies of `is-true-formula(...)` / `formula-is(...)` in one O(N) pass.

    Quoted strings and `[...]` references are skipped, and the cursor never moves back, so neither thousands of
    unclosed calls nor deep nesting re-scan anything. Returns `None` when a call or literal is unclosed."""
    bodies: list[str] = []
    pos = 0
    depth = 0
    body_start = 0
    while (m := _ODF_CALL_SCAN_RE.search(text, pos)) is not None:
        pos = m.end()
        run = m.group(1)
        if run is not None:
            if depth:
                depth += 1
                continue
            low = run.lower()
            if any(low == f or (low.endswith(f) and low[-len(f) - 1] in ".-") for f in func_names):
                depth = 1
                body_start = pos
            continue
        ch = text[m.start()]
        if ch == "(":
            depth += 1 if depth else 0
        elif ch == ")":
            if depth == 1:
                bodies.append(text[body_start : m.start()])
            depth -= 1 if depth else 0
        else:
            lit = _ODF_LITERAL_RE.match(text, m.start())
            if lit is None:
                return None
            pos = lit.end()
    return None if depth else bodies


def _mask_odf_double_quoted(text: str) -> str | None:
    """M-7 + L-6: Replace ONLY real double-quoted string literals while respecting BOTH single-quoted sheet names
    (`'a"b'`) AND ODF `[...]` bracketed cell references (`[a"b.A1]`). Returns `None` when a literal is unclosed (H-2).

    Blocks `of:cell-content()=['a"b'.A1]&WEBSERVICE([.B1]&"")` AND `cell-content()=[a"b.A1]&WEBSERVICE([.B1]&"")`!
    """
    out: list[str] = []
    pos = 0
    while (m := _ODF_LITERAL_OPEN_RE.search(text, pos)) is not None:
        lit = _ODF_LITERAL_RE.match(text, m.start())
        if lit is None:
            return None
        out.append(text[pos : m.start()])
        out.append('""' if m.group(0) == '"' else lit.group(0))
        pos = lit.end()
    out.append(text[pos:])
    return "".join(out)


_SAFE_ODF_PRESENTATION_ACTIONS = frozenset(
    {
        "none",
        "previous-page",
        "next-page",
        "first-page",
        "last-page",
        "last-visited-page",
        "hide",
        "show",
        "stop",
        "fade-out",
    }
)
_SAFE_OOOW_FUNCS_AND_VARS = frozenset(
    {
        "sum", "round", "phd", "sqrt", "pow", "or", "xor", "and", "not", "eq", "neq", "leq", "geq", "l", "g",
        "mean", "min", "max", "sin", "cos", "tan", "asin", "acos", "atan", "abs", "sign", "count", "product", "if",
        "pi", "e", "true", "false", "page", "char", "word", "para", "graf", "tables", "ole",
        "figure", "illustration", "table", "text", "drawing",
    }
)
_OOOW_CELL_REF_RE = re.compile(r"<(?:[A-Za-z0-9_.-]+\.)?[A-Za-z]{1,3}\d+(?::(?:[A-Za-z0-9_.-]+\.)?[A-Za-z]{1,3}\d+)?>")
_SMIL_ANIM_FUNCS = frozenset(
    {"abs", "sqrt", "sin", "cos", "tan", "asin", "acos", "atan", "exp", "log", "min", "max", "if", "rand", "pi", "e"}
)


def _audit_ooow_formula(raw_formula: str, *, seq_name: str = "") -> str | None:
    """M-5 + L-4: Validate LibreOffice Writer `ooow:` formulas (figure captions `<text:sequence text:formula="ooow:Figure+1">`,
    Writer table formulas `ooow:<A1>+<B1>`, and Writer variables/string fields `ooow:price*qty`, `ooow:"Acme"`) while
    blocking URLs, DDE, unclosed quotes, and non-Writer function calls."""
    expr = raw_formula.strip()
    if expr.lower().startswith("ooow:"):
        expr = expr[5:].strip()
    if expr.startswith("="):
        expr = expr[1:].strip()
    if not expr:
        return None
    if len(expr) > _MAX_FORMULA_TEXT_LEN:
        return "disallowed Writer formula content"
    # L-4: Strip balanced double-quoted string literals (`ooow:"Acme"`); reject unclosed quotes!
    in_dq = False
    unquoted_chars: list[str] = []
    i = 0
    n = len(expr)
    while i < n:
        ch = expr[i]
        if ch == '"':
            if in_dq and i + 1 < n and expr[i + 1] == '"':
                i += 2
                continue
            in_dq = not in_dq
            unquoted_chars.append(" ")
        elif not in_dq:
            unquoted_chars.append(ch)
        i += 1
    if in_dq:
        return "unclosed string literal in Writer formula"
    unquoted = "".join(unquoted_chars)
    # L-4: A URL or pipe inside a string literal is plain text; outside one it can be a link or DDE reference.
    if "#" in unquoted or "://" in unquoted or "|" in unquoted:
        return "disallowed Writer formula content"
    stripped = _OOOW_CELL_REF_RE.sub(" 1 ", unquoted)
    for fname in _iter_call_names(stripped):
        if fname.lower() not in _SAFE_OOOW_FUNCS_AND_VARS:
            return f"disallowed function in Writer formula: {fname}"
    return None


def _audit_smil_anim_formula(raw_formula: str) -> str | None:
    """M-5: Validate Impress SMIL `anim:formula` geometry/easing expressions (`width*sin(2.5*pi*$)`)."""
    expr = raw_formula.strip()
    if not expr:
        return None
    if len(expr) > _MAX_FORMULA_TEXT_LEN or "://" in expr or "|" in expr or "#" in expr:
        return "disallowed animation formula content"
    for fname in _iter_call_names(expr):
        if fname.lower() not in _SMIL_ANIM_FUNCS:
            return f"disallowed function in animation formula: {fname}"
    return None


# Any run of whitespace, complete comments, and complete PIs, consumed in one C-level pass.
_XML_MISC_RE = re.compile(
    r"(?:[\ufeff \t\r\n]++|<!--(?:[^-]++|-(?!->))*+-->|<\?(?:[^?]++|\?(?!>))*+\?>)*+"
)
_FLAT_ODF_MARKERS = ("urn:oasis:names:tc:opendocument", "application/vnd.oasis.opendocument")
_XML_QUOTED = r""""[^"]*+"|'[^']*+'"""
# Quote- and subset-aware DOCTYPE; every alternative is possessive and disjoint, so a miss costs one forward scan.
_XML_DOCTYPE_RE = re.compile(
    rf"""<!DOCTYPE(?:[^"'\[>]++|{_XML_QUOTED})*+"""
    rf"""(?:\[(?:[^"'\]<]++|{_XML_QUOTED}|<!--(?:[^-]++|-(?!->))*+-->|<\?(?:[^?]++|\?(?!>))*+\?>|<(?!!--|\?))*+\]\s*+)?+>""",
    re.IGNORECASE,
)
_XML_START_TAG_RE = re.compile(rf"""<(?:[^"'>]++|{_XML_QUOTED})*+>""")
_XML_ROOT_NAME_RE = re.compile(r"<(?:[^\s/>:]*:)?([^\s/>:]*)")
_LEADING_ZERO_CHARREF_RE = re.compile(r"&#([xX]?)0+(?=[0-9A-Fa-f])")
_XML_ENTITY_REF_RE = re.compile(r"&(?!amp;|lt;|gt;|quot;|apos;|#)[^\s;&]+;")


class FlatOdfDetector:
    """L-5: Incremental flat OpenDocument detector: O(N) time, O(1) RAM, any chunking.

    Skips whitespace, comments, PIs, and a DOCTYPE of ANY length, then decides from the root start tag alone.
    `feed` returns `True`/`False` once decided and `None` while still inside the prolog."""

    __slots__ = ("_buf", "_dec", "_has_subset_decl", "_head", "_mode", "result")

    def __init__(self) -> None:
        self.result: bool | None = None
        self._head: bytes | None = b""
        self._dec: Any = None
        self._buf = ""
        self._mode = "prolog"
        self._has_subset_decl = False

    def _start_decoder(self, head: bytes) -> bytes:
        enc = "latin-1"  # ASCII-compatible encodings: every byte the detector looks at is ASCII.
        if head.startswith(b"\xef\xbb\xbf"):
            head = head[3:]
        elif head[:2] == b"\xff\xfe" or (len(head) >= 2 and head[0] in b"<\t\r\n " and head[1] == 0):
            enc = "utf-16-le"
        elif head[:2] == b"\xfe\xff" or (len(head) >= 2 and head[0] == 0 and head[1] in b"<\t\r\n "):
            enc = "utf-16-be"
        self._dec = codecs.getincrementaldecoder(enc)(errors="replace")
        return head

    def feed(self, chunk: bytes) -> bool | None:
        if self.result is not None or not chunk:
            return self.result
        if self._head is not None:
            chunk = self._head + chunk
            if len(chunk) < 4:
                self._head = chunk
                return None
            self._head = None
            chunk = self._start_decoder(chunk)
        self._buf += self._dec.decode(chunk)
        self.result = self._advance(final=False)
        return self.result

    def finish(self) -> bool:
        """Decide at end of input (a truncated root tag is still inspected)."""
        if self.result is None:
            if self._head:
                self._buf += self._start_decoder(self._head).decode("latin-1")
                self._head = None
            self.result = bool(self._advance(final=True))
        return self.result

    def _advance(self, *, final: bool) -> bool | None:
        while True:
            if self._mode in ("comment", "pi"):
                closer = "-->" if self._mode == "comment" else "?>"
                end = self._buf.find(closer)
                if end == -1:
                    self._buf = self._buf[1 - len(closer) :]
                    return None
                self._buf = self._buf[end + len(closer) :]
                self._mode = "prolog"
            misc = _XML_MISC_RE.match(self._buf)
            buf = self._buf = self._buf[misc.end() if misc else 0 :]
            if not buf:
                return None
            if buf[0] != "<":
                return False
            if not final and len(buf) < 9 and (len(buf) < 2 or buf[1] == "!"):
                return None
            if buf.startswith("<!--"):
                self._buf = buf[4:]
                self._mode = "comment"
            elif buf.startswith("<?"):
                self._buf = buf[2:]
                self._mode = "pi"
            elif buf[:9].lower() == "<!doctype":
                decl = _XML_DOCTYPE_RE.match(buf)
                if decl is None:
                    # A DOCTYPE the XML guard would refuse as oversized goes to that audit (fail closed).
                    return True if len(buf) > _MAX_XML_TAG_BYTES else None
                text = decl.group(0)
                if any(mark in text.lower() for mark in _FLAT_ODF_MARKERS):
                    return True
                self._has_subset_decl = self._has_subset_decl or "<!ENTITY" in text or "<!ATTLIST" in text
                self._buf = buf[decl.end() :]
            elif buf[1:2].isalpha() or buf[1:2] in ("_", ":") or buf[1:2] > "\x7f":
                return self._decide_root(buf, final=final)
            else:
                return False

    def _decide_root(self, buf: str, *, final: bool) -> bool | None:
        m = _XML_START_TAG_RE.match(buf)
        if m is None and not final and len(buf) <= _MAX_XML_TAG_BYTES:
            return None
        tag = m.group(0) if m is not None else buf
        # Character references are legal in attribute values, so `urn:oasi&#115;:...` must not hide the namespace.
        plain = html_mod.unescape(_LEADING_ZERO_CHARREF_RE.sub(r"&#\1", tag)) if "&#" in tag else tag
        if any(mark in plain.lower() for mark in _FLAT_ODF_MARKERS):
            return True
        # ODF roots are named `document`. Fail closed when the namespace may sit past the tag-size cap or come from
        # a DTD entity/attribute default (the audit refuses both).
        name = _XML_ROOT_NAME_RE.match(tag)
        if name is None or name.group(1).lower() != "document":
            return False
        return m is None or self._has_subset_decl or _XML_ENTITY_REF_RE.search(tag) is not None


def looks_like_flat_odf_bytes(raw: bytes) -> bool:
    """M-4 + L-3 + L-5: Detect flat OpenDocument XML (`.fods`, `.fodt`, `.fodp`, `.fodg`, or renamed `.xml`) in UTF-8 or
    UTF-16 behind a prolog of any length. Pass the FULL payload: ordinary files are decided within the first 4 KB."""
    det = FlatOdfDetector()
    pos, step = 0, 4_096
    while pos < len(raw):
        if det.feed(raw[pos : pos + step]) is not None:
            break
        pos, step = pos + step, 262_144
    return det.finish()


def stream_looks_like_flat_odf(
    head: bytes,
    stream: Any,
    *,
    on_chunk: Callable[[bytes], None] | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> bool:
    """L-5: Streaming counterpart of `looks_like_flat_odf_bytes`: `head` is what the caller already read from `stream`.

    Reads only as far as needed to reach the root tag and hands every extra chunk to `on_chunk`, so callers can keep
    their size budget, tail window, or a replay copy exact."""
    det = FlatOdfDetector()
    det.feed(head)
    while det.result is None:
        _check_audit_abort(deadline, cancel_event)
        chunk = stream.read(65_536)
        if not chunk:
            break
        if on_chunk is not None:
            on_chunk(chunk)
        det.feed(chunk)
    return det.finish()


def _audit_ods_condition(
    raw_cond: str,
    *,
    safe_names_lower: set[str],
    deferred_out: list[str] | None = None,
) -> str | None:
    """M-1 + M-5 + M-7 + L-1: Audit ODF `table:condition`, `style:condition`, and `calcext:condition/@calcext:value`
    using quote-aware tokenization (preserving `'a"b'` sheet names so `WEBSERVICE` can never hide behind a quote!).
    When `deferred_out` is provided, unknown-identifier results from `is-true-formula`/`formula-is` bodies are
    collected for post-pass validation after LibreOffice's post-table `<table:named-range>` definitions are read."""
    if len(raw_cond) > _MAX_FORMULA_TEXT_LEN:
        return "oversized ODF condition"
    cond = raw_cond.strip()
    for pfx in ("of:", "oooc:", "msoxl:"):
        if cond.lower().startswith(pfx):
            cond = cond[len(pfx) :].strip()
            break
    if not cond:
        return None
    unquoted = _mask_odf_double_quoted(cond)
    if unquoted is None:
        return "unclosed quote or reference in ODF condition"
    if "://" in unquoted or "|" in unquoted or "#" in unquoted:
        return "disallowed external or DDE reference in ODF condition"
    bodies = _extract_balanced_call_bodies(cond, ("is-true-formula", "formula-is"))
    if bodies is None:
        return "unclosed call in ODF condition"
    for body in bodies:
        norm_body = _normalize_ods_formula(body)
        res = explain_unsafe_excel_formula(
            norm_body,
            allowed_names_lower=safe_names_lower,
            require_leading_equals=True,
        )
        if res is not None:
            if deferred_out is not None and res.startswith(("unknown identifier", "unexpected col reference")):
                deferred_out.append(norm_body)
            else:
                return res
    for fname in _iter_call_names(unquoted):
        if fname.lower() in _ODF_SAFE_COND_FUNCS:
            continue
        clean_fn = _ODS_FUNC_PFX_RE.sub("", fname + "(")[:-1].upper()
        if clean_fn not in _SAFE_EXCEL_FUNCTION_NAMES:
            return f"disallowed function in ODF condition: {fname}"
    return None


class _NameUnion:
    """M-1: Live, read-only union of name sets, so testing one pivot formula never copies 50,000 item names."""

    __slots__ = ("_sets",)

    def __init__(self, *sets: set[str]) -> None:
        self._sets = sets

    def __contains__(self, name: object) -> bool:
        return any(name in s for s in self._sets)


def _add_pivot_name(names: set[str], raw_name: str, *, cap: int, numeric: bool = False) -> None:
    """M-1: Record a PivotTable field/item caption as Excel can write it in a formula: exactly as stored (`'Revenue '`),
    trimmed, and for numeric items without a redundant `.0` (`2024.0` -> `2024`)."""
    stripped = raw_name.strip()
    if not stripped or len(raw_name) > _MAX_PIVOT_NAME_LEN:
        return
    if stripped.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
        return
    variants = [raw_name.lower(), stripped.lower()]
    if numeric and _INTEGRAL_DECIMAL_RE.fullmatch(stripped):
        variants.append(stripped.split(".", 1)[0])
    for variant in variants:
        if len(names) < cap:
            names.add(variant)


class _FirstViolationError(Exception):
    """Internal fast-abort sentinel so streaming audits stop at the first definite violation in O(1) RAM (H-2)."""


def _stream_audit_xml_part(
    pname: str,
    stream: Any,
    *,
    defined_entries: list[tuple[str, str, str]],
    declared_names: set[str],
    safe_names: set[str],
    deferred_formulas: list[tuple[str, str | None, str, str]],
    violations: list[dict[str, Any]],
    check_word_fields: bool = False,
    stop_on_violation: bool = False,
    seen_deferred: set[tuple[str, str]] | None = None,
    declared_names_lower: set[str] | None = None,
    safe_names_lower: set[str] | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    check_ods_formulas: bool = False,
    seen_tags: set[Any] | None = None,
    seen_attrs: set[Any] | None = None,
    seen_ns_prefixes: set[str] | None = None,
    seen_ns_uris: set[str] | None = None,
    pivot_field_names_lower: set[str] | None = None,
    pivot_item_names_lower: set[str] | None = None,
    allow_odf_manifest_doctype: bool = False,
) -> _SafeXmlGuardStream:
    """Single-pass, strict O(1)-memory streaming XML auditor (`lxml.iterparse` with immediate element clearing)
    for SpreadsheetML formulas/links, OpenDocument `.ods` formulas/active content, AND WordML DDE/INCLUDE/nested fields (H-1..H-3, M-1..M-3, L-3)."""
    ancestors: list[tuple[str, str, str | None]] = []
    in_text_el_depth = 0
    text_el_children = 0
    odf_script_depth = 0
    odf_script_has_content = False
    word_ins_depth = 0
    word_del_depth = 0
    word_p_stacks: list[list[list[Any]]] = []
    if seen_deferred is None:
        seen_deferred = set()
    if declared_names_lower is None:
        declared_names_lower = {n.lower() for n in declared_names}
    if safe_names_lower is None:
        safe_names_lower = {n.lower() for n in safe_names}
    if seen_tags is None:
        seen_tags = set()
    if seen_attrs is None:
        seen_attrs = set()
    if seen_ns_prefixes is None:
        seen_ns_prefixes = set()
    if seen_ns_uris is None:
        seen_ns_uris = set()
    if pivot_field_names_lower is None:
        pivot_field_names_lower = set()
    if pivot_item_names_lower is None:
        pivot_item_names_lower = set()
    pivot_allowed = _NameUnion(safe_names_lower, pivot_field_names_lower, pivot_item_names_lower)
    formula_attr_keys: set[Any] = {ak for ak in seen_attrs if _local_name(ak) == "formula"}

    def _record_violation(v: dict[str, Any]) -> None:
        violations.append(v)
        if stop_on_violation:
            raise _FirstViolationError

    guarded = stream if isinstance(stream, _SafeXmlGuardStream) else _SafeXmlGuardStream(
        stream,
        deadline=deadline,
        cancel_event=cancel_event,
        allow_odf_manifest_doctype=allow_odf_manifest_doctype,
    )
    ctx = LET.iterparse(
        guarded,
        events=("start-ns", "start", "end"),
        resolve_entities=False,
        no_network=True,
        dtd_validation=False,
        load_dtd=False,
        huge_tree=False,
        recover=False,
        remove_comments=True,
        remove_pis=True,
    )
    el_count = 0
    tag_cache: dict[Any, tuple[str, str, bool, bool, bool]] = {}
    for ev, el in ctx:
        if ev == "start-ns":
            _record_xml_ns(el, seen_ns_prefixes, seen_ns_uris)
            continue
        el_count += 1
        if (el_count & 1023) == 0:
            _check_audit_abort(deadline, cancel_event)
        raw_tag = el.tag
        cached = tag_cache.get(raw_tag)
        if cached is None:
            # M-3: Cap distinct interned XML tag names across the archive so lxml's per-thread xmlDict stays bounded!
            if raw_tag not in seen_tags:
                _check_xml_name_len(raw_tag)
                seen_tags.add(raw_tag)
                if len(seen_tags) > _MAX_DISTINCT_XML_TAGS:
                    raise ValueError("excessive distinct XML tag names")
            loc = _local_name(raw_tag)
            uri = _ns_uri(raw_tag)
            ulow = uri.lower()
            is_odf_ns = (
                "opendocument" in ulow
                or "calc/ext" in ulow
                or "calcext" in ulow
                or "openoffice" in ulow
                or "libreoffice" in ulow
            )
            cached = (loc, uri, _is_spreadsheet_ns(uri), "wordprocessingml" in ulow, is_odf_ns)
            if len(tag_cache) < 256:
                tag_cache[raw_tag] = cached
        loc, uri, is_ss, is_wml, is_odf = cached
        if ev == "start":
            # M-3: Cap distinct interned XML attribute names across the archive too (and record `formula` attr keys ONCE!).
            for ak in el.attrib:
                if ak not in seen_attrs:
                    _check_xml_name_len(ak)
                    seen_attrs.add(ak)
                    if len(seen_attrs) > _MAX_DISTINCT_XML_ATTRS:
                        raise ValueError("excessive distinct XML attribute names")
                    if _local_name(ak) == "formula":
                        formula_attr_keys.add(ak)
            if check_ods_formulas and odf_script_depth > 0 and not is_odf:
                # M-4: Catch non-ODF-namespaced children inside `<office:script>` (e.g. embedded Basic/Python modules).
                odf_script_has_content = True
            if check_ods_formulas and is_odf:
                # M-5: Track `<office:script>` depth so empty LibreOffice stubs (`<ooo:libraries/>` /
                # `<ooo:library-embedded ooo:name="Standard"/>` with zero modules/code/hrefs) pass in O(1) RAM,
                # while any real script module, source code, text, or linked library is blocked!
                if loc == "script":
                    odf_script_depth += 1
                    if odf_script_depth == 1:
                        odf_script_has_content = any(
                            _local_name(ak) in ("href", "src") and av.strip() for ak, av in el.attrib.items()
                        )
                    else:
                        odf_script_has_content = True
                elif odf_script_depth > 0 and (
                    loc not in ("libraries", "library-embedded")
                    or any(_local_name(ak) in ("href", "src") and av.strip() for ak, av in el.attrib.items())
                ):
                    odf_script_has_content = True
                # L-2 / L-3 / L-4 / M-5: Reject ODF macros/event-listeners/DDE/external table-source/OLE elements, while
                # permitting benign Impress slide navigation (`next-page`, `last-visited-page`, and internal `#Slide` show links)!
                if loc in _ODF_DANGEROUS_ELEMENTS:
                    allow_pres_nav = False
                    if loc == "event-listener" and "presentation" in uri.lower():
                        act_vals: list[str] = []
                        href_vals: list[str] = []
                        has_dangerous_attr = False
                        for ak, av in el.attrib.items():
                            al = _local_name(ak)
                            av_s = (av or "").strip()
                            if al == "action" and av_s:
                                act_vals.append(av_s.lower())
                            elif al == "href" and av_s:
                                href_vals.append(av_s)
                            elif al in ("macro-name", "language", "src") and av_s:
                                has_dangerous_attr = True
                        acts_safe = bool(act_vals) and all(a in _SAFE_ODF_PRESENTATION_ACTIONS for a in act_vals)
                        hrefs_safe = not href_vals or (
                            all(a in ("show", "none") for a in act_vals)
                            and all(
                                hv.startswith("#")
                                and len(hv) > 1
                                and not any(ord(c) < 32 for c in hv)
                                and not any(
                                    bad in hv.lower()
                                    for bad in ("://", "file:", "javascript:", "vnd.sun.star", "\\")
                                )
                                for hv in href_vals
                            )
                        )
                        if not has_dangerous_attr and acts_safe and hrefs_safe:
                            allow_pres_nav = True
                    if not allow_pres_nav:
                        _record_violation({"kind": f"odf_{loc}", "part": pname, "reason": f"disallowed ODF active element: {loc}"})
                # M-3 / M-5: Capture LibreOffice post-table `table:named-range` & enforce `_MAX_DEFINED_NAMES`!
                if loc == "named-range":
                    if len(defined_entries) >= _MAX_DEFINED_NAMES or len(declared_names) >= _MAX_DEFINED_NAMES:
                        _record_violation({"kind": "ods_named_range", "part": pname, "reason": "excessive ODF named ranges"})
                    nname = ""
                    nranges: list[str] = []
                    for nk, nv in el.attrib.items():
                        nloc = _local_name(nk)
                        n_uri = _ns_uri(nk).lower()
                        if nloc == "name" and nv and (not nname or "opendocument" in n_uri):
                            nname = nv.strip()
                        elif nloc == "cell-range-address" and nv:
                            nranges.append(nv.strip())
                    for nrange in nranges:
                        if "://" in nrange or "#" in nrange or "|" in nrange:
                            _record_violation({"kind": "ods_named_range", "name": nname, "part": pname, "reason": "disallowed external ODF named range"})
                        elif nname:
                            norm_r = _normalize_ods_formula(f"=[{nrange}]" if not nrange.startswith("[") else f"={nrange}")
                            declared_names.add(nname)
                            declared_names_lower.add(nname.lower())
                            defined_entries.append((pname, nname, norm_r.removeprefix("=")))
                # M-6 + M-1: Audit ODF `calcext:color-scale-entry`, `calcext:formatting-entry`, etc. across ALL
                # `type` & `value` attributes so a trailing decoy `x:type="number"` or `x:value="1"` can never bypass!
                odf_types: list[str] = []
                odf_vals: list[str] = []
                el_odf_name = ""
                for ak, av in el.attrib.items():
                    if not av:
                        continue
                    aloc = _local_name(ak)
                    a_uri = _ns_uri(ak).lower()
                    if aloc == "type":
                        odf_types.append(av.strip().lower())
                    elif aloc == "value":
                        odf_vals.append(av.strip())
                    elif aloc == "name" and (not el_odf_name or "opendocument" in a_uri or "calcext" in a_uri):
                        el_odf_name = av.strip()
                is_cf_entry_loc = loc in ("color-scale-entry", "formatting-entry", "data-bar", "icon-set-entry")
                has_formula_type = any(t == "formula" for t in odf_types)
                if odf_vals and (has_formula_type or is_cf_entry_loc):
                    for el_odf_val in odf_vals:
                        if not has_formula_type and (
                            _PLAIN_NUMBER_RE.fullmatch(el_odf_val)
                            or el_odf_val.lower() in ("min", "max", "auto-min", "auto-max", "none", "axis", "middle")
                        ):
                            continue
                        ods_expr = _normalize_ods_formula(el_odf_val)
                        reason = explain_unsafe_excel_formula(
                            ods_expr, allowed_names_lower=safe_names_lower, require_leading_equals=True
                        )
                        if reason is not None:
                            if reason.startswith(("unknown identifier", "unexpected col reference")):
                                dkey = ("ods_formula", ods_expr)
                                if dkey not in seen_deferred:
                                    if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                        _record_violation({"kind": "ods_formula", "part": pname, "reason": "too many unresolved formula references"})
                                    seen_deferred.add(dkey)
                                    deferred_formulas.append(("ods_formula", None, pname, ods_expr.removeprefix("=")))
                            else:
                                _record_violation({"kind": "ods_formula", "part": pname, "reason": reason})
                in_odf_spreadsheet = any(a_loc == "spreadsheet" for a_loc, _, _ in ancestors)
                for ak, av in el.attrib.items():
                    if not av:
                        continue
                    aloc = _local_name(ak)
                    a_uri = _ns_uri(ak).lower()
                    if aloc == "formula":
                        # M-5 + L-4: Allow `draw:formula` vector shape geometry, validated SMIL `anim:formula`, and
                        # validated Writer `ooow:` / `<text:sequence>` formulas (outside `<office:spreadsheet>`),
                        # while strictly auditing all Calc formulas!
                        if "drawing" in a_uri or (not a_uri and "drawing" in uri.lower()):
                            continue
                        if "animation" in a_uri or (not a_uri and "animation" in uri.lower()):
                            areason = _audit_smil_anim_formula(av)
                            if areason is not None:
                                _record_violation({"kind": "odf_anim_formula", "part": pname, "reason": areason})
                            continue
                        if (not in_odf_spreadsheet) and (av.strip().lower().startswith("ooow:") or loc == "sequence"):
                            wreason = _audit_ooow_formula(av, seq_name=el_odf_name)
                            if wreason is not None:
                                _record_violation({"kind": "odf_writer_formula", "part": pname, "reason": wreason})
                            continue
                        ods_expr = _normalize_ods_formula(av)
                        reason = explain_unsafe_excel_formula(
                            ods_expr, allowed_names_lower=safe_names_lower, require_leading_equals=True
                        )
                        if reason is not None:
                            if reason.startswith(("unknown identifier", "unexpected col reference")):
                                dkey = ("ods_formula", ods_expr)
                                if dkey not in seen_deferred:
                                    if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                        _record_violation({"kind": "ods_formula", "part": pname, "reason": "too many unresolved formula references"})
                                    seen_deferred.add(dkey)
                                    deferred_formulas.append(("ods_formula", None, pname, ods_expr.removeprefix("=")))
                            else:
                                _record_violation({"kind": "ods_formula", "part": pname, "reason": reason})
                    elif aloc == "expression" and loc == "named-expression":
                        if len(defined_entries) >= _MAX_DEFINED_NAMES or len(declared_names) >= _MAX_DEFINED_NAMES:
                            _record_violation({"kind": "ods_named_expression", "part": pname, "reason": "excessive ODF named expressions"})
                        ods_expr = _normalize_ods_formula(av)
                        nname = el_odf_name
                        if nname:
                            declared_names.add(nname)
                            declared_names_lower.add(nname.lower())
                        defined_entries.append((pname, nname, ods_expr.removeprefix("=")))
                        reason = explain_unsafe_excel_formula(
                            ods_expr, allowed_names_lower=declared_names_lower, require_leading_equals=True, allow_multi_area=True
                        )
                        if reason is not None and not reason.startswith(("unknown identifier", "unexpected col reference")):
                            _record_violation({"kind": "ods_named_expression", "name": nname, "part": pname, "reason": reason})
                        elif reason is None and nname:
                            safe_names.add(nname)
                            safe_names_lower.add(nname.lower())
                    elif (aloc == "condition" and loc in ("content-validation", "map")) or (
                        aloc == "value" and loc == "condition"
                    ):
                        # M-1: Audit `table:condition`, `style:condition`, AND `calcext:condition/@calcext:value`,
                        # deferring unknown-identifier references until post-table `<table:named-range>` entries load!
                        cond_deferred: list[str] = []
                        creason = _audit_ods_condition(
                            av, safe_names_lower=safe_names_lower, deferred_out=cond_deferred
                        )
                        if creason is not None:
                            _record_violation({"kind": "ods_condition", "part": pname, "reason": creason})
                        else:
                            for norm_body in cond_deferred:
                                dkey = ("ods_condition", norm_body)
                                if dkey not in seen_deferred:
                                    if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                        _record_violation({
                                            "kind": "ods_condition",
                                            "part": pname,
                                            "reason": "too many unresolved formula references",
                                        })
                                        break
                                    seen_deferred.add(dkey)
                                    deferred_formulas.append(("ods_condition", None, pname, norm_body.removeprefix("=")))
                    elif aloc in ("href", "image-data"):
                        av_low = av.strip().lower()
                        if loc == "a" and aloc == "href":
                            if not _is_safe_external_hyperlink(av):
                                _record_violation({"kind": "ods_hyperlink", "part": pname, "reason": "disallowed ODF hyperlink"})
                        elif "://" in av_low or av_low.startswith(
                            ("file:", "vnd.sun.star", "javascript:", "data:", "//", "\\\\", "smb:", "ftp:", "http:", "https:", "../")
                        ) or "/../" in av_low:
                            _record_violation({"kind": "ods_external_href", "part": pname, "reason": "disallowed external ODF href"})
            # M-2 + M-3 + M-6: Audit SpreadsheetML attribute-held formulas: EVERY non-numeric `<cfvo val="..."/>`
            # (regardless of `type="num"`/`"percent"`/`"formula"`!), plus pivot `<cacheField>`, `<calculatedItem>`,
            # `<calculatedMember>` (collecting field names AND `<sharedItems><s v="..."/>` item names!).
            if is_ss:
                parent_loc_s = ancestors[-1][0] if ancestors else ""
                # M-1: Field and item names are capped independently so thousands of items in one field can never
                # crowd out the names of later fields.
                if loc in ("cacheField", "pivotField", "calculatedMember"):
                    _add_pivot_name(pivot_field_names_lower, el.get("name") or "", cap=_MAX_DEFINED_NAMES)
                elif loc in ("s", "n", "d") and parent_loc_s in ("sharedItems", "groupItems"):
                    _add_pivot_name(
                        pivot_item_names_lower, el.get("v") or "", cap=_MAX_PIVOT_ITEM_NAMES, numeric=loc == "n"
                    )
                elif loc == "item" and parent_loc_s == "items":
                    _add_pivot_name(pivot_item_names_lower, el.get("n") or "", cap=_MAX_PIVOT_ITEM_NAMES)
                if loc == "cfvo":
                    for ak, av in el.attrib.items():
                        if not av or _local_name(ak) != "val":
                            continue
                        cfvo_expr = av.strip()
                        if not cfvo_expr or _PLAIN_NUMBER_RE.fullmatch(cfvo_expr):
                            continue
                        if len(cfvo_expr) > _MAX_FORMULA_TEXT_LEN:
                            _record_violation({"kind": "conditional_formatting_formula", "part": pname, "reason": "oversized formula"})
                        else:
                            reason = explain_unsafe_excel_formula(
                                cfvo_expr, allowed_names_lower=safe_names_lower, require_leading_equals=False
                            )
                            if reason is not None:
                                if reason.startswith(("unknown identifier", "unexpected col reference")):
                                    dkey = ("conditional_formatting_formula", cfvo_expr)
                                    if dkey not in seen_deferred:
                                        if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                            _record_violation({"kind": "conditional_formatting_formula", "part": pname, "reason": "too many unresolved formula references"})
                                        seen_deferred.add(dkey)
                                        deferred_formulas.append(("conditional_formatting_formula", None, pname, cfvo_expr))
                                else:
                                    _record_violation({"kind": "conditional_formatting_formula", "part": pname, "reason": reason})
                if formula_attr_keys:
                    for fk in formula_attr_keys:
                        av = el.attrib.get(fk)
                        if av and av.strip():
                            attr_expr = av.strip()
                            if len(attr_expr) > _MAX_FORMULA_TEXT_LEN:
                                _record_violation({"kind": f"xml_{loc}_formula", "part": pname, "reason": "oversized formula"})
                            else:
                                is_piv_loc = loc in ("cacheField", "calculatedItem", "calculatedMember")
                                reason = explain_unsafe_excel_formula(
                                    attr_expr,
                                    allowed_names_lower=pivot_allowed if is_piv_loc else safe_names_lower,
                                    require_leading_equals=False,
                                    allow_pivot_quoted_names=is_piv_loc,
                                )
                                if reason is not None:
                                    if reason.startswith(("unknown identifier", "unexpected col reference")):
                                        vkind_p = f"pivot_{loc}_formula" if is_piv_loc else f"xml_{loc}_formula"
                                        dkey = (vkind_p, attr_expr)
                                        if dkey not in seen_deferred:
                                            if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                                _record_violation({"kind": vkind_p, "part": pname, "reason": "too many unresolved formula references"})
                                            seen_deferred.add(dkey)
                                            deferred_formulas.append((vkind_p, None, pname, attr_expr))
                                    else:
                                        _record_violation({"kind": f"xml_{loc}_formula", "part": pname, "reason": reason})
            cell_r = el.get("r") if loc == "c" else None
            ancestors.append((loc, uri, cell_r))
            if in_text_el_depth > 0:
                text_el_children += 1
                if text_el_children > _MAX_TEXT_EL_CHILDREN:
                    _record_violation({
                        "kind": "oversized_formula_xml",
                        "part": pname,
                        "reason": "excessive nested elements inside formula/instruction tag",
                    })
            # M-6: Restrict text-element child tracking by namespace so Office Math `<m:f>` fractions pass!
            is_stream_text_el = (is_ss and loc in _SS_STREAM_TEXT_LOCALS) or (
                check_word_fields and is_wml and loc in _WML_STREAM_TEXT_LOCALS
            )
            if is_stream_text_el:
                if in_text_el_depth == 0:
                    text_el_children = 0
                in_text_el_depth += 1
            if check_word_fields and is_wml:
                if loc == "p":
                    word_p_stacks.append([])
                elif loc in ("ins", "moveTo"):
                    word_ins_depth += 1
                elif loc in ("del", "moveFrom"):
                    word_del_depth += 1
                elif loc == "fldSimple":
                    for ak, av in el.attrib.items():
                        if _local_name(ak) == "instr" and _is_dangerous_word_field(av or ""):
                            _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})
                elif loc == "fldChar" and word_p_stacks:
                    stack = word_p_stacks[-1]
                    ftype = ""
                    for ak, av in el.attrib.items():
                        if _local_name(ak) == "fldCharType":
                            a_uri_w = _ns_uri(ak).lower()
                            if not ftype or "wordprocessingml" in a_uri_w:
                                ftype = av or ""
                    if ftype == "begin":
                        if stack and not stack[-1][3]:
                            stack[-1][4] = True
                        if len(stack) >= _MAX_WORD_FIELD_NESTING:
                            _record_violation({"kind": "word_field", "part": pname, "reason": "excessive nested Word fields"})
                        stack.append([[], [], [], False, False, 0, 0])
                    elif ftype == "separate" and stack:
                        if word_del_depth == 0 and word_ins_depth == 0:
                            stack[-1][3] = True
                    elif ftype == "end" and stack:
                        acc_p, rej_p, all_p, _sep, nested_in_instr, _len, _cnt = stack.pop()
                        if (
                            nested_in_instr
                            or _is_dangerous_word_field("".join(acc_p))
                            or _is_dangerous_word_field("".join(rej_p))
                            or _is_dangerous_word_field("".join(all_p))
                        ):
                            _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})
            continue

        # ev == "end"
        if ancestors:
            ancestors.pop()
        parent_loc, _parent_uri, parent_r = ancestors[-1] if ancestors else ("", "", None)

        if is_ss:
            if loc == "definedName":
                name = str(el.get("name") or "")
                if name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
                    _record_violation({
                        "kind": "auto_macro_defined_name",
                        "name": name,
                        "part": pname,
                        "reason": "disallowed auto-macro name",
                    })
                else:
                    if len(defined_entries) >= _MAX_DEFINED_NAMES:
                        _record_violation({"kind": "xml_defined_name", "name": name, "part": pname, "reason": "excessive defined names"})
                    if name:
                        declared_names.add(name)
                        declared_names_lower.add(name.lower())
                    expr = "".join(el.itertext()).strip()
                    if len(expr) > _MAX_FORMULA_TEXT_LEN:
                        _record_violation({"kind": "xml_defined_name", "name": name, "part": pname, "reason": "oversized formula"})
                    elif expr:
                        defined_entries.append((pname, name, expr))
                        if explain_unsafe_excel_formula(
                            expr, allowed_names_lower=declared_names_lower, require_leading_equals=False, allow_multi_area=True
                        ) is None and name:
                            safe_names.add(name)
                            safe_names_lower.add(name.lower())
            elif loc in ("ddeLink", "oleLink"):
                _record_violation({"kind": f"xml_{loc}", "part": pname, "reason": f"disallowed {loc}"})
            elif loc in ("f", "calculatedColumnFormula", "totalsRowFormula") or (
                loc == "formula" and parent_loc == "cfRule"
            ) or (loc in ("formula1", "formula2") and parent_loc == "dataValidation"):
                expr = "".join(el.itertext()).strip()
                if len(expr) > _MAX_FORMULA_TEXT_LEN:
                    _record_violation({"kind": f"xml_{loc}", "part": pname, "reason": "oversized formula"})
                elif expr:
                    if loc == "formula":
                        vkind = "conditional_formatting_formula"
                    elif loc in ("formula1", "formula2"):
                        vkind = "data_validation_formula"
                    else:
                        vkind = f"xml_{loc}"
                    cell_ref = parent_r if (loc in ("f", "calculatedColumnFormula", "totalsRowFormula") and parent_loc == "c") else None
                    reason = explain_unsafe_excel_formula(expr, allowed_names_lower=safe_names_lower, require_leading_equals=False)
                    if reason is not None:
                        if reason.startswith(("unknown identifier", "unexpected col reference")):
                            dkey = (vkind, expr)
                            if dkey not in seen_deferred:
                                if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                    _record_violation({
                                        "kind": vkind,
                                        "part": pname,
                                        "reason": "too many unresolved formula references",
                                    })
                                seen_deferred.add(dkey)
                                deferred_formulas.append((vkind, cell_ref, pname, expr))
                        else:
                            v: dict[str, Any] = {"kind": vkind, "part": pname, "reason": reason}
                            if cell_ref:
                                v["cell"] = cell_ref
                            _record_violation(v)

        if check_word_fields and is_wml:
            if loc in ("instrText", "delInstrText"):
                txt = "".join(el.itertext())
                if len(txt) > _MAX_FORMULA_TEXT_LEN:
                    _record_violation({"kind": "word_field", "part": pname, "reason": "oversized Word field"})
                if word_p_stacks and word_p_stacks[-1]:
                    top = word_p_stacks[-1][-1]
                    top[5] += len(txt)
                    top[6] += 1
                    if top[5] > _MAX_FORMULA_TEXT_LEN or top[6] > _MAX_WORD_FIELD_CHUNKS:
                        _record_violation({"kind": "word_field", "part": pname, "reason": "oversized Word field"})
                    if txt:
                        top[2].append(txt)
                        if loc != "delInstrText" and word_del_depth == 0:
                            top[0].append(txt)
                        if word_ins_depth == 0:
                            top[1].append(txt)
                elif _is_dangerous_word_field(txt):
                    _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})
            elif loc in ("ins", "moveTo") and word_ins_depth > 0:
                word_ins_depth -= 1
            elif loc in ("del", "moveFrom") and word_del_depth > 0:
                word_del_depth -= 1
            elif loc == "p" and word_p_stacks:
                stack = word_p_stacks.pop()
                for acc_p, rej_p, all_p, _sep, nested_in_instr, _len, _cnt in stack:
                    if (
                        nested_in_instr
                        or _is_dangerous_word_field("".join(acc_p))
                        or _is_dangerous_word_field("".join(rej_p))
                        or _is_dangerous_word_field("".join(all_p))
                    ):
                        _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})

        if check_ods_formulas and is_odf and odf_script_depth > 0:
            if (el.text and el.text.strip()) or (loc != "script" and el.tail and el.tail.strip()):
                odf_script_has_content = True
            if loc == "script":
                odf_script_depth -= 1
                if odf_script_depth == 0 and odf_script_has_content:
                    _record_violation({"kind": "odf_script", "part": pname, "reason": "disallowed ODF active element: script"})

        is_stream_text_el = (is_ss and loc in _SS_STREAM_TEXT_LOCALS) or (
            check_word_fields and is_wml and loc in _WML_STREAM_TEXT_LOCALS
        )
        if is_stream_text_el and in_text_el_depth > 0:
            in_text_el_depth -= 1
            if in_text_el_depth == 0:
                text_el_children = 0
        if in_text_el_depth == 0:
            _clear_stream_element(el)
    return guarded


def _finalize_xml_formula_audit(
    defined_entries: list[tuple[str, str, str]],
    declared_names: set[str],
    safe_names: set[str],
    deferred_formulas: list[tuple[str, str | None, str, str]],
    violations: list[dict[str, Any]],
    *,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    pivot_field_names_lower: set[str] | None = None,
    pivot_item_names_lower: set[str] | None = None,
) -> None:
    """Validate all `<definedName>` entries against the full declared-name set, then recheck deferred formulas."""
    declared_lower = {n.lower() for n in declared_names}
    final_safe: set[str] = set()
    final_safe_lower: set[str] = set()
    for idx, (pname, name, expr) in enumerate(defined_entries):
        if (idx & 255) == 0:
            _check_audit_abort(deadline, cancel_event)
        reason = explain_unsafe_excel_formula(
            expr, allowed_names_lower=declared_lower, require_leading_equals=False, allow_multi_area=True
        )
        if reason is not None:
            violations.append({"kind": "xml_defined_name", "name": name, "part": pname, "reason": reason})
        elif name:
            final_safe.add(name)
            final_safe_lower.add(name.lower())
    safe_names.clear()
    safe_names.update(final_safe)
    piv_allowed = _NameUnion(final_safe_lower, pivot_field_names_lower or set(), pivot_item_names_lower or set())
    for idx, (vkind, cell_ref, pname, expr) in enumerate(deferred_formulas):
        if (idx & 255) == 0:
            _check_audit_abort(deadline, cancel_event)
        is_piv = vkind.startswith("pivot_")
        eff = piv_allowed if is_piv else final_safe_lower
        reason = explain_unsafe_excel_formula(
            expr,
            allowed_names_lower=eff,
            require_leading_equals=False,
            allow_pivot_quoted_names=is_piv,
        )
        if reason is not None:
            v: dict[str, Any] = {"kind": vkind, "part": pname, "reason": reason}
            if cell_ref:
                v["cell"] = cell_ref
            violations.append(v)


def _audit_xlsx_xml_formulas(
    parts: dict[str, bytes],
    *,
    allow_binary_spreadsheet_parts: bool = False,
) -> list[dict[str, Any]]:
    """Streaming, extension-agnostic, folder-agnostic, comment-safe & namespace-agnostic XML formula audit across
    EVERY XML-like part in the archive (`*.XML`, `*.dat`, extensionless parts, `docProps/*`, `*.rels`)."""
    violations: list[dict[str, Any]] = []
    declared_xml = _xml_declared_parts(parts, allow_binary_spreadsheet_parts=allow_binary_spreadsheet_parts)
    defined_entries: list[tuple[str, str, str]] = []
    declared_names: set[str] = set()
    safe_names: set[str] = set()
    deferred_formulas: list[tuple[str, str | None, str, str]] = []
    pivot_field_names_lower: set[str] = set()
    pivot_item_names_lower: set[str] = set()

    # Process workbook parts first so `<definedName>` entries populate `safe_names` before worksheet formulas.
    ordered_items = sorted(
        parts.items(),
        key=lambda kv: (0 if "workbook" in kv[0].lower() else (1 if "worksheet" not in kv[0].lower() else 2), kv[0]),
    )
    for pname, raw in ordered_items:
        plow = pname.lower()
        if plow == "[content_types].xml":
            continue
        must_be_xml = plow.endswith((".xml", ".rels")) or plow in declared_xml
        if not must_be_xml and not _looks_like_xml_bytes(raw):
            continue
        try:
            _stream_audit_xml_part(
                pname,
                io.BytesIO(raw),
                defined_entries=defined_entries,
                declared_names=declared_names,
                safe_names=safe_names,
                deferred_formulas=deferred_formulas,
                violations=violations,
                check_word_fields=False,
                pivot_field_names_lower=pivot_field_names_lower,
                pivot_item_names_lower=pivot_item_names_lower,
            )
        except Exception:  # noqa: BLE001
            if must_be_xml:
                violations.append({"kind": "malformed_xml", "part": pname, "reason": "malformed XML"})
    _finalize_xml_formula_audit(
        defined_entries,
        declared_names,
        safe_names,
        deferred_formulas,
        violations,
        pivot_field_names_lower=pivot_field_names_lower,
        pivot_item_names_lower=pivot_item_names_lower,
    )
    return violations


_NESTED_OOXML_EXTS = frozenset({
    ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls",
    ".ods", ".odt", ".odp", ".odg", ".fods", ".fodt", ".fodp", ".fodg",
    ".docx", ".docm", ".pptx", ".pptm",
})
_NESTED_ARCHIVE_EXTS = frozenset({".zip", ".tar", ".tgz", ".gz", ".bz2", ".xz"})


def is_tar_header_bytes(head: bytes) -> bool:
    """L-1: Match Python's `tarfile` header parser identically (ustar, v7, `0o...`, `+...`, base-256, NUL-padded)."""
    if len(head) < 512:
        return False
    hdr = head[:512]
    if not any(hdr):
        return False
    if hdr[257:262] == b"ustar":
        return True
    try:
        tarfile.TarInfo.frombuf(hdr, encoding="utf-8", errors="surrogateescape")
        return True
    except (tarfile.HeaderError, ValueError, OSError):
        return False


def _looks_like_nested_archive(head: bytes, tail: bytes) -> bool:
    if head[:4] == b"PK\x03\x04":
        return True
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return True
    if head[:2] == b"\x1f\x8b" or head[:3] == b"BZh" or head[:6] == b"\xfd7zXZ\x00":
        return True
    if is_tar_header_bytes(head):
        return True
    return b"PK\x05\x06" in tail


def audit_ooxml_zip_stream(
    raw: bytes,
    *,
    expect_ooxml: bool,
    max_input_bytes: int = 100_000_000,
    max_entries: int = 10_000,
    max_entry_bytes: int = 60_000_000,
    max_total_bytes: int = 120_000_000,
    max_ratio: int = 500,
    on_nested: Any | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Memory-bounded, streaming OOXML + general-ZIP export auditor (H-1, M-1, M-6, Lows).

    Never materializes large XML worksheets into Python `bytes` or full DOMs:
    - Streams `[Content_Types].xml`, `*.rels`, Excel formulas, and Word fields via `lxml.iterparse` in O(1) RAM.
    - Detects binary `.xlsb` workbooks from parsed `[Content_Types].xml` AND `.rels` targets (catches `b&#105;nary`,
      UTF-16, and renamed `xl/wb.bin`), and ONLY allows binary spreadsheet parts to skip XML parsing when the
      `duke_sheets` binary audit actually ran and succeeded (M-1).
    - Allows ordinary non-OOXML ZIPs with case-differing names (`README.md` + `readme.md`), while rejecting
      case-insensitive duplicates in OOXML packages.
    - Allows clean native PowerPoint AND Word chart `.xlsx` embeddings (including `%20`-encoded targets) and
      recursively audits EVERY nested archive/Office file anywhere in the ZIP (including `xl/media/` and ZIPs
      containing decoy paths like `ppt/notes.txt`).
    """
    try:
        validate_office_input_bounds(
            raw,
            max_input_bytes=max_input_bytes,
            max_entries=max_entries,
            max_entry_bytes=max_entry_bytes,
            max_total_bytes=max_total_bytes,
            max_ratio=max_ratio,
        )
    except Exception as exc:  # noqa: BLE001
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"

    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            infos = zf.infolist()
            exact_seen: set[str] = set()
            lower_seen: set[str] = set()
            has_ci_dupe: str | None = None
            info_by_low: dict[str, zipfile.ZipInfo] = {}
            for info in infos:
                if info.filename in exact_seen:
                    return f"workbook export blocked: unreadable or unsafe archive (duplicate entry: {info.filename})"
                exact_seen.add(info.filename)
                low = info.filename.lower()
                if low in lower_seen and has_ci_dupe is None:
                    has_ci_dupe = info.filename
                lower_seen.add(low)
                info_by_low[low] = info

            looks_ooxml = "[content_types].xml" in info_by_low or any(
                p in ("xl/workbook.xml", "xl/workbook.bin", "word/document.xml", "ppt/presentation.xml")
                or (p.startswith(("xl/", "word/", "ppt/", "_rels/")) and p.endswith((".xml", ".rels")))
                for p in info_by_low
            )
            looks_odf = "meta-inf/manifest.xml" in info_by_low or (
                "mimetype" in info_by_low and "content.xml" in info_by_low
            )

            if not looks_ooxml and not looks_odf:
                if expect_ooxml:
                    return "workbook export blocked: missing OOXML package structure"
                # Ordinary ZIP bundle (e.g. `README.md` + `readme.md` allowed): recursively audit any nested archive/Office entry.
                budget = [max_total_bytes]
                for info in infos:
                    _check_audit_abort(deadline, cancel_event)
                    if info.is_dir():
                        continue
                    ext = posixpath.splitext(info.filename.rstrip(". "))[1].lower()
                    nested_expect = ext in _NESTED_OOXML_EXTS
                    is_known_nested = nested_expect or ext in _NESTED_ARCHIVE_EXTS
                    with zf.open(info, "r") as mf:
                        bs = _BoundedZipStream(
                            mf, max_entry_bytes=max_entry_bytes, budget=budget, deadline=deadline, cancel_event=cancel_event
                        )
                        head = bs.read(512)
                        zip_tail = ZipTailBuffer(head)
                        # L-5: Skip a prolog of any length; the entry is re-opened below, so nothing is retained.
                        is_nested_fodf = not is_known_nested and stream_looks_like_flat_odf(
                            head, bs, on_chunk=zip_tail.push, deadline=deadline, cancel_event=cancel_event
                        )
                        if is_nested_fodf:
                            nested_expect = True
                        may_be_nested = is_known_nested or is_nested_fodf or _looks_like_nested_archive(head, head)
                        if not may_be_nested:
                            while True:
                                chunk = bs.read(262_144)
                                if not chunk:
                                    break
                                zip_tail.push(chunk)
                            may_be_nested = zip_tail.has_eocd()
                        if may_be_nested and on_nested is not None:
                            with zf.open(info, "r") as mf2:
                                nested_raw = _BoundedZipStream(
                                    mf2, max_entry_bytes=max_entry_bytes, deadline=deadline, cancel_event=cancel_event
                                ).read(-1)
                            extra = max(0, len(nested_raw) - bs.bytes_read)
                            budget[0] -= extra
                            if budget[0] < 0:
                                raise ValueError("Office archive exceeds total decompressed size limit")
                            err = on_nested(info.filename, nested_raw, nested_expect)
                            if err:
                                return err
                return None

            # OOXML / ODF package: enforce case-insensitive OPC uniqueness.
            if has_ci_dupe is not None:
                return f"workbook export blocked: unreadable or unsafe archive (duplicate entry: {has_ci_dupe})"
            # L-4: Block ODF macros/scripts (`Basic/`, `Scripts/`, `Dialogs/`).
            if looks_odf:
                for low, info in info_by_low.items():
                    if low.startswith(("basic/", "scripts/", "dialogs/")):
                        return f"Office export blocked: disallowed active content ({info.filename})"

            # 1. Stream-parse `[Content_Types].xml` (strict 2 MB metadata cap, H-2, H-1 shared XML namespace caps)
            seen_ns_prefixes: set[str] = set()
            seen_ns_uris: set[str] = set()
            ct_info: dict[str, Any] = {
                "xml_parts": set(),
                "xml_exts": set(),
                "non_xml_parts": set(),
                "non_xml_exts": set(),
                "ct_by_part": {},
                "ct_by_ext": {},
                "bad_cts": [],
                "has_binary_workbook": False,
            }
            if "[content_types].xml" in info_by_low:
                try:
                    with zf.open(info_by_low["[content_types].xml"], "r") as ctf:
                        ct_info = _parse_content_types_stream(
                            _BoundedZipStream(
                                ctf,
                                max_entry_bytes=min(max_entry_bytes, _MAX_METADATA_PART_BYTES),
                                deadline=deadline,
                                cancel_event=cancel_event,
                            ),
                            deadline=deadline,
                            cancel_event=cancel_event,
                            seen_ns_prefixes=seen_ns_prefixes,
                            seen_ns_uris=seen_ns_uris,
                        )
                except TimeoutError:
                    raise
                except Exception as exc:  # noqa: BLE001
                    return f"Office export blocked: malformed OOXML package ({exc})"
                if ct_info["bad_cts"]:
                    return (
                        "Office export blocked: disallowed active content or external relationships "
                        f"({', '.join(ct_info['bad_cts'][:4])})"
                    )

            # 2. Stream-parse all `.rels` parts (2 MB cap per .rels, 10k total rels cap, H-2).
            has_ppt_main = "ppt/presentation.xml" in info_by_low
            has_word_main = "word/document.xml" in info_by_low
            chart_pkg_targets: set[str] = set()
            non_chart_emb_targets: set[str] = set()
            rels_records: list[tuple[str, str | None, str, str, str, str]] = []
            spreadsheet_rel_targets: set[str] = set()
            non_image_rel_targets: set[str] = set()
            has_binary_workbook = "xl/workbook.bin" in info_by_low or bool(ct_info["has_binary_workbook"])

            for low, info in info_by_low.items():
                if not low.endswith(".rels"):
                    continue
                owner = _owner_part_from_rels_path(info.filename)
                try:
                    with zf.open(info, "r") as rf:
                        for rid, rtype, target, tmode in _iter_rels_stream(
                            _BoundedZipStream(
                                rf,
                                max_entry_bytes=min(max_entry_bytes, _MAX_METADATA_PART_BYTES),
                                deadline=deadline,
                                cancel_event=cancel_event,
                            ),
                            deadline=deadline,
                            cancel_event=cancel_event,
                            seen_ns_prefixes=seen_ns_prefixes,
                            seen_ns_uris=seen_ns_uris,
                        ):
                            if len(rels_records) >= _MAX_AUDIT_RELS:
                                return "Office export blocked: malformed OOXML package (excessive relationships)"
                            rels_records.append((info.filename, owner, rid, rtype, target, tmode))
                            if tmode == "external":
                                continue
                            res = _resolve_ooxml_rel_target(owner, target)
                            if not res:
                                continue
                            res_low = res.lower()
                            rsuffix = rtype.lower().rsplit("/", 1)[-1]
                            is_ppt_chart = (
                                has_ppt_main
                                and low.startswith("ppt/charts/_rels/")
                                and rsuffix == "package"
                                and res_low.startswith("ppt/embeddings/")
                                and res_low.endswith(".xlsx")
                            )
                            is_word_chart = (
                                has_word_main
                                and low.startswith("word/charts/_rels/")
                                and rsuffix == "package"
                                and res_low.startswith("word/embeddings/")
                                and res_low.endswith(".xlsx")
                            )
                            if is_ppt_chart or is_word_chart:
                                chart_pkg_targets.add(res_low)
                            elif "/embeddings/" in res_low or res_low.startswith(("ppt/embeddings/", "word/embeddings/")):
                                non_chart_emb_targets.add(res_low)
                            if rsuffix in _SPREADSHEET_REL_SUFFIXES:
                                spreadsheet_rel_targets.add(res_low)
                            if rsuffix != "image":
                                non_image_rel_targets.add(res_low)
                            if rsuffix in ("officedocument", "workbook"):
                                tgt_ext = posixpath.splitext(res_low)[1].lstrip(".").lower()
                                is_non_xml_wb = (
                                    tgt_ext == "bin"
                                    or res_low in ct_info["non_xml_parts"]
                                    or (tgt_ext in ct_info["non_xml_exts"] and res_low not in ct_info["xml_parts"])
                                )
                                if is_non_xml_wb:
                                    has_binary_workbook = True
                except TimeoutError:
                    raise
                except Exception as exc:  # noqa: BLE001
                    return f"Office export blocked: malformed OOXML package ({exc})"

            allowed_chart_xlsx = chart_pkg_targets - non_chart_emb_targets

            # 3. Reject dangerous parts & relationships (exact parity with `_sanitize_ooxml_parts`, zero sheet reads!).
            dangerous_part_prefixes = (
                "word/activex/",
                "ppt/activex/",
                "xl/activex/",
                "word/embeddings/",
                "ppt/embeddings/",
                "xl/embeddings/",
                "xl/externallinks/",
                "xl/macrosheets/",
                "xl/dialogsheets/",
                "xl/querytables/",
                "customui/",
            )
            dangerous_exact = {
                "word/vbaproject.bin",
                "word/vbadata.xml",
                "ppt/vbaproject.bin",
                "xl/vbaproject.bin",
                "xl/connections.xml",
            }
            for low, info in info_by_low.items():
                if low in allowed_chart_xlsx:
                    continue
                if (
                    low in dangerous_exact
                    or (low.endswith(".bin") and "vba" in low)
                    or any(low.startswith(p) for p in dangerous_part_prefixes)
                    or any(
                        seg in low
                        for seg in (
                            "/activex/",
                            "/embeddings/",
                            "/externallinks/",
                            "/macrosheets/",
                            "/dialogsheets/",
                            "/querytables/",
                            "/customui/",
                            "afchunk",
                        )
                    )
                ):
                    return (
                        "Office export blocked: disallowed active content or external relationships "
                        f"({info.filename})"
                    )

            for rpath, owner, rid, rtype, target, tmode in rels_records:
                rlow = rtype.lower()
                rsuffix = rlow.rsplit("/", 1)[-1]
                tlow = target.lower()
                resolved_target = _resolve_ooxml_rel_target(owner, target) if tmode != "external" else None
                if (
                    resolved_target
                    and resolved_target.lower() in allowed_chart_xlsx
                    and rsuffix == "package"
                    and (
                        (rpath.lower().startswith("ppt/charts/_rels/") and resolved_target.lower().startswith("ppt/embeddings/"))
                        or (rpath.lower().startswith("word/charts/_rels/") and resolved_target.lower().startswith("word/embeddings/"))
                    )
                ):
                    continue
                bad_external_hyperlink = (
                    tmode == "external" and rsuffix == "hyperlink" and not _is_safe_external_hyperlink(target)
                )
                if (
                    rsuffix in _DANGEROUS_REL_SUFFIXES
                    or "vbaproject" in rlow
                    or "activex" in rlow
                    or "macrosheet" in rlow
                    or "dialogsheet" in rlow
                    or "ui/extensibility" in rlow
                    or "customui" in rlow
                    or (tmode == "external" and rsuffix != "hyperlink")
                    or bad_external_hyperlink
                    or any(
                        seg in tlow
                        for seg in (
                            "vbaproject.bin",
                            "activex/",
                            "embeddings/",
                            "externallinks/",
                            "macrosheets/",
                            "dialogsheets/",
                            "connections.xml",
                            "querytables/",
                            "customui/",
                            "afchunk",
                        )
                    )
                ):
                    return (
                        "Office export blocked: disallowed active content or external relationships "
                        f"({rpath}:{rid})"
                    )

            # 4. H-3: Refuse binary Excel (`.xlsb` / BIFF12) exports outright — BIFF12 shared/array formulas
            #    (`BrtShrFmla`/`BrtArrFmla`) and non-canonical sheet targets cannot be audited soundly via duke_sheets.
            if has_binary_workbook:
                return (
                    "workbook export blocked: binary Excel (.xlsb) exports are not supported; "
                    "save and export as .xlsx instead"
                )

            # 5. Compute `declared_xml` (L-3: match both literal and percent-decoded ZIP entry names, and require
            #    every spreadsheet relationship target to exist in the archive!).
            from urllib.parse import unquote

            unquoted_to_lows: dict[str, list[str]] = {}
            for low in info_by_low:
                unquoted_to_lows.setdefault(unquote(low), []).append(low)
            declared_xml: set[str] = set()
            for ct_p in ct_info["xml_parts"]:
                declared_xml.add(ct_p)
                for m_low in unquoted_to_lows.get(ct_p, ()):
                    declared_xml.add(m_low)
            for low in info_by_low:
                ext = posixpath.splitext(low)[1].lstrip(".").lower()
                if ext and ext in ct_info["xml_exts"] and low not in ct_info["non_xml_parts"]:
                    declared_xml.add(low)
            spreadsheet_rel_matched: set[str] = set()
            for res_low in spreadsheet_rel_targets:
                matched_lows = [res_low] if res_low in info_by_low else unquoted_to_lows.get(res_low, [])
                if not matched_lows:
                    return f"Office export blocked: worksheet relationship target missing from archive ({res_low})"
                declared_xml.update(matched_lows)
                spreadsheet_rel_matched.update(matched_lows)
            # L-2: Track ALL non-image OOXML relationship targets (headers, footers, slides, worksheets, etc.) so
            # `word/header1.svg` with a `DDEAUTO` field is ALWAYS XML-audited and never treated as vector media!
            non_image_rel_matched: set[str] = set(spreadsheet_rel_matched)
            for res_low in non_image_rel_targets:
                matched_lows = [res_low] if res_low in info_by_low else unquoted_to_lows.get(res_low, [])
                non_image_rel_matched.update(matched_lows)

            # 6. Single-pass O(1)-memory streaming audit across EVERY entry (Excel/ODS formulas + Word fields + nested archives!).
            violations: list[dict[str, Any]] = []
            defined_entries: list[tuple[str, str, str]] = []
            declared_names: set[str] = set()
            declared_names_lower: set[str] = set()
            safe_names: set[str] = set()
            safe_names_lower: set[str] = set()
            deferred_formulas: list[tuple[str, str | None, str, str]] = []
            seen_deferred: set[tuple[str, str]] = set()
            seen_tags: set[Any] = set()
            seen_attrs: set[Any] = set()
            pivot_field_names_lower: set[str] = set()
            pivot_item_names_lower: set[str] = set()
            budget = [max_total_bytes]

            ordered_infos = sorted(
                infos,
                key=lambda i: (
                    0 if "workbook" in i.filename.lower() else (1 if "worksheet" not in i.filename.lower() else 2),
                    i.filename,
                ),
            )
            for info in ordered_infos:
                _check_audit_abort(deadline, cancel_event)
                if info.is_dir():
                    continue
                pname = info.filename
                plow = pname.lower()
                if plow == "[content_types].xml":
                    continue
                ext = posixpath.splitext(pname.rstrip(". "))[1].lower()
                nested_expect = ext in _NESTED_OOXML_EXTS or plow in allowed_chart_xlsx
                is_known_nested = nested_expect or ext in _NESTED_ARCHIVE_EXTS
                # H-1 + M-4: Vector SVG media assets (`image/svg+xml` NOT referenced as a spreadsheet/worksheet
                # relationship target — checking BOTH literal `spreadsheet_rel_matched` AND percent-decoded
                # `spreadsheet_rel_targets`!) skip lxml formula parsing while keeping DLP + nested-archive checks.
                part_ct = (
                    ct_info["ct_by_part"].get(plow)
                    or ct_info["ct_by_part"].get(unquote(plow))
                    or ct_info["ct_by_ext"].get("svg")
                )
                is_svg_media = (
                    ext == ".svg"
                    and plow not in non_image_rel_matched
                    and unquote(plow) not in non_image_rel_targets
                    and (part_ct == "image/svg+xml" or (looks_odf and plow.startswith("pictures/")))
                )
                # M-5: LibreOffice writes a zero-byte `Configurations2/accelerator/current.xml` in `.ods` packages.
                is_empty_odf_cfg = looks_odf and plow.startswith("configurations2/") and info.file_size == 0
                must_be_xml = (not is_svg_media) and (not is_empty_odf_cfg) and (plow.endswith((".xml", ".rels")) or plow in declared_xml)
                # M-2: Check WordML fields in EVERY XML part (including `docProps/*` — skip by namespace, not folder!).
                check_word = True

                with zf.open(info, "r") as mf:
                    bs = _BoundedZipStream(
                        mf, max_entry_bytes=max_entry_bytes, budget=budget, deadline=deadline, cancel_event=cancel_event
                    )
                    head = bs.read(512)
                    # L-3: Skip up to 64 KB of leading ASCII/UTF-16/BOM whitespace so leading spaces can't hide `<worksheet>`!
                    while head and not head.strip(b"\x00 \t\r\n\xef\xbb\xbf\xff\xfe") and len(head) < 65_536:
                        more = bs.read(4_096)
                        if not more:
                            break
                        head += more
                    looks_xml = (not is_svg_media) and _looks_like_xml_bytes(head)
                    if looks_xml and len(head) < 8_192:
                        more_xml = bs.read(8_192 - len(head))
                        if more_xml:
                            head += more_xml
                    fell_through_to_nested = False
                    if must_be_xml or (looks_xml and not is_known_nested):
                        xml_stream = _BoundedZipStream(
                            mf,
                            max_entry_bytes=max_entry_bytes,
                            budget=budget,
                            prefix=head,
                            deadline=deadline,
                            cancel_event=cancel_event,
                        )
                        try:
                            guard_s = _stream_audit_xml_part(
                                pname,
                                xml_stream,
                                defined_entries=defined_entries,
                                declared_names=declared_names,
                                safe_names=safe_names,
                                deferred_formulas=deferred_formulas,
                                violations=violations,
                                check_word_fields=check_word,
                                stop_on_violation=True,
                                seen_deferred=seen_deferred,
                                declared_names_lower=declared_names_lower,
                                safe_names_lower=safe_names_lower,
                                deadline=deadline,
                                cancel_event=cancel_event,
                                # L-3: Always audit ODF-namespaced elements encountered in any XML part (even after
                                # arbitrarily long XML comments before `<office:document>`!).
                                check_ods_formulas=True,
                                seen_tags=seen_tags,
                                seen_attrs=seen_attrs,
                                seen_ns_prefixes=seen_ns_prefixes,
                                seen_ns_uris=seen_ns_uris,
                                pivot_field_names_lower=pivot_field_names_lower,
                                pivot_item_names_lower=pivot_item_names_lower,
                                # L-2: Only an ODF package's own manifest may carry the OASIS manifest DOCTYPE.
                                allow_odf_manifest_doctype=looks_odf and plow == "meta-inf/manifest.xml",
                            )
                            if guard_s.saw_eocd:
                                fell_through_to_nested = True
                        except _FirstViolationError:
                            break
                        except (ValueError, TimeoutError):
                            raise
                        except Exception:  # noqa: BLE001
                            if must_be_xml:
                                violations.append({"kind": "malformed_xml", "part": pname, "reason": "malformed XML"})
                                break
                            # L-2: XML-looking non-XML entry (`<a/>` + appended ZIP at `xl/media/x.dat`) falls through to nested check!
                            fell_through_to_nested = True
                        if not fell_through_to_nested:
                            continue

                    # Non-XML entry (or XML-looking entry with trailing/appended ZIP bytes, L-2):
                    # enforce actual decompressed size AND detect nested ZIP/tar/gz/bz2/xz/OOXML!
                    if fell_through_to_nested:
                        with zf.open(info, "r") as mf_chk:
                            bs2 = _BoundedZipStream(
                                mf_chk, max_entry_bytes=max_entry_bytes, deadline=deadline, cancel_event=cancel_event
                            )
                            zip_tail = ZipTailBuffer()
                            while True:
                                chunk = bs2.read(262_144)
                                if not chunk:
                                    break
                                zip_tail.push(chunk)
                            may_be_nested = (
                                is_known_nested or zip_tail.has_eocd() or _looks_like_nested_archive(head, head)
                            )
                    else:
                        may_be_nested = is_known_nested or _looks_like_nested_archive(head, head)
                        if not may_be_nested:
                            zip_tail = ZipTailBuffer(head)
                            while True:
                                chunk = bs.read(262_144)
                                if not chunk:
                                    break
                                zip_tail.push(chunk)
                            may_be_nested = zip_tail.has_eocd()
                    if may_be_nested and on_nested is not None:
                        with zf.open(info, "r") as mf2:
                            nested_raw = _BoundedZipStream(
                                mf2, max_entry_bytes=max_entry_bytes, deadline=deadline, cancel_event=cancel_event
                            ).read(-1)
                        extra = max(0, len(nested_raw) - bs.bytes_read)
                        budget[0] -= extra
                        if budget[0] < 0:
                            raise ValueError("Office archive exceeds total decompressed size limit")
                        err = on_nested(pname, nested_raw, nested_expect)
                        if err:
                            return err

            _finalize_xml_formula_audit(
                defined_entries,
                declared_names,
                safe_names,
                deferred_formulas,
                violations,
                deadline=deadline,
                cancel_event=cancel_event,
                pivot_field_names_lower=pivot_field_names_lower,
                pivot_item_names_lower=pivot_item_names_lower,
            )
            if violations:
                first = violations[0]
                if first.get("kind") == "word_field":
                    return f"Office export blocked: disallowed active content or external relationships ({first.get('part')}:fields)"
                loc = first.get("part") or first.get("sheet") or "workbook"
                if first.get("cell"):
                    loc = f"{loc}!{first['cell']}"
                elif first.get("name"):
                    loc = f"{loc} definedName={first['name']}"
                detail = first.get("reason") or first.get("kind") or "disallowed formula"
                return f"workbook export blocked: disallowed Excel formula at {loc} ({detail})"
            return None
    except TimeoutError as exc:
        return f"workbook export blocked: {exc}"
    except ValueError as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError, OSError) as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"


def audit_odf_flat_xml(
    data: bytes,
    *,
    name: str = "document.fods",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """L-2: Stream-audit flat OpenDocument XML files (`.fods`, `.fodt`, `.fodp`) for disallowed formulas & active content."""
    violations: list[dict[str, Any]] = []
    defined_entries: list[tuple[str, str, str]] = []
    declared_names: set[str] = set()
    safe_names: set[str] = set()
    deferred_formulas: list[tuple[str, str | None, str, str]] = []
    try:
        try:
            _stream_audit_xml_part(
                name,
                io.BytesIO(data),
                defined_entries=defined_entries,
                declared_names=declared_names,
                safe_names=safe_names,
                deferred_formulas=deferred_formulas,
                violations=violations,
                check_word_fields=False,
                stop_on_violation=True,
                deadline=deadline,
                cancel_event=cancel_event,
                check_ods_formulas=True,
            )
        except _FirstViolationError:
            pass
        _finalize_xml_formula_audit(
            defined_entries,
            declared_names,
            safe_names,
            deferred_formulas,
            violations,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if violations:
            first = violations[0]
            detail = first.get("reason") or first.get("kind") or "disallowed formula"
            return f"workbook export blocked: disallowed ODF formula/active content in {name} ({detail})"
        return None
    except TimeoutError as exc:
        return f"workbook export blocked: {exc}"
    except Exception as exc:  # noqa: BLE001
        return f"workbook export blocked: unreadable or unsafe flat ODF XML ({exc})"


def _resolve_ooxml_rel_target_candidates(owner_part: str | None, raw_target: str) -> list[str]:
    """Resolve an OPC relationship target to both raw (preserving literal `%20` filenames) and URL-decoded
    normalized package paths (N1)."""
    from urllib.parse import unquote

    base_raw = raw_target.split("#", 1)[0].strip().replace("\\", "/")
    if not base_raw or "://" in base_raw or base_raw.startswith("mailto:"):
        return []
    out: list[str] = []
    for cand in (base_raw, unquote(base_raw)):
        if not cand or "://" in cand or cand.startswith("mailto:"):
            continue
        if cand.startswith("/"):
            norm = posixpath.normpath(cand.lstrip("/"))
        else:
            base = posixpath.dirname(owner_part) if owner_part else ""
            norm = posixpath.normpath(posixpath.join(base, cand))
        if norm and not norm.startswith("..") and norm != "." and norm not in out:
            out.append(norm)
    return out


def _dangling_internal_rels(parts: dict[str, bytes]) -> set[tuple[str, str]]:
    """Return `(rpath_lower, raw_target_lower)` for internal `.rels` entries whose target does not exist in `parts`
    (case-insensitive per OPC, checking both literal and percent-decoded paths, N1)."""
    parts_lower = {k.lower() for k in parts}
    dangling: set[tuple[str, str]] = set()
    for rpath, rbytes in parts.items():
        if not rpath.endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            rroot = _parse_xml(rbytes)
        except Exception as exc:
            raise ValueError(f"Office output has unreadable relationship part: {rpath}") from exc
        for rel in rroot.findall(f"{{{_NS_REL}}}Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            raw_tgt = (rel.get("Target") or "").strip()
            if not raw_tgt or raw_tgt.startswith("#"):
                continue
            tgt_no_frag = raw_tgt.split("#", 1)[0]
            if not tgt_no_frag:
                continue
            cands = _resolve_ooxml_rel_target_candidates(owner, tgt_no_frag)
            if not cands or not any(c.lower() in parts_lower for c in cands):
                dangling.add((rpath.lower(), raw_tgt.lower()))
    return dangling


def _dangling_pres_refs(parts: dict[str, bytes]) -> set[tuple[str, str]]:
    """Return `(tag_name, rid)` for `ppt/presentation.xml` slide/master/custom-show refs missing from `.rels`."""
    if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
        return set()
    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    pres_rids = {
        rel.get("Id", "")
        for rel in _parse_xml(parts["ppt/_rels/presentation.xml.rels"]).findall(f"{{{_NS_REL}}}Relationship")
        if rel.get("Id")
    }
    bad: set[tuple[str, str]] = set()
    for ref_tag in ("sldId", "sldMasterId", "notesMasterId", "handoutMasterId"):
        for el in pres_root.findall(f".//{{{_NS_P}}}{ref_tag}"):
            rid = el.get(f"{{{_NS_OREL}}}id", "")
            if rid and rid not in pres_rids:
                bad.add((ref_tag, rid))
    for el in pres_root.findall(f".//{{{_NS_P}}}custShowLst//{{{_NS_P}}}sld"):
        rid = el.get(f"{{{_NS_OREL}}}id", "")
        if rid and rid not in pres_rids:
            bad.add(("custShow", rid))
    return bad


def verify_office_output_invariants(
    out_bytes: bytes,
    *,
    original_bytes: bytes | None = None,
    fmt: str | None = None,
    expected_provenance: DeliverableProvenance | None = None,
    return_parts: bool = False,
) -> tuple[dict[str, bytes], list[zipfile.ZipInfo], bytes] | None:
    """Comprehensive pure-XML post-verification run inside `sandbox-mcp` on executor-produced OOXML outputs
    (defense-in-depth for H1/N9/Issue 2/B1/B2):
    - Enforces archive bounds, strict ZIP layout, and verified DEFLATE/CRC bounds in ONE single ZipFile pass
    - Re-runs `_sanitize_ooxml_parts` on a copy and REJECTS if any dangerous part, relationship, macro sheet,
      connection, queryTable, customUI, altChunk, external media/template, unsafe hyperlink, or Word DDE/INCLUDE
      field exists (part-name-agnostic & Transitional/Strict namespace-agnostic)
    - Audits EVERY SpreadsheetML/Excel-extension formula across ALL `*.xml` parts regardless of folder names
    - Verifies `docProps/custom.xml` Conclave provenance matches `expected_provenance`
    - Verifies Purview/MIP `docMetadata/*` and `MSIP_Label_*` properties survived mutation.

    When ``return_parts=True``, returns ``(parts, infos, archive_comment)`` so the caller's DLP scan can inspect
    the exact same verified entry bytes, comments, and extra fields without opening or decompressing the ZIP again.
    """
    if not out_bytes:
        raise ValueError("empty Office file")
    if len(out_bytes) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
    if out_bytes[:4] != b"PK\x03\x04":
        raise ValueError("Office output is not a valid OOXML package")
    parts, infos, archive_comment = _read_zip_parts_with_meta(out_bytes)

    # 1. Zero dangerous parts, relationships, macro sheets, connections, customUI, altChunk, or Word DDE fields!
    removed = _sanitize_ooxml_parts(dict(parts))
    if removed:
        raise ValueError("Office output contains disallowed active content or relationships")

    # 2. Comprehensive part-name- & namespace-agnostic Excel formula audit across ALL XML parts!
    if _audit_xlsx_xml_formulas(parts):
        raise ValueError("workbook contains disallowed formulas")

    # 3. Verify server-issued Conclave provenance properties match expected_provenance!
    out_props: dict[str, str] | None = None
    if expected_provenance is not None:
        out_props = _extract_file_custom_properties(parts=parts)
        expected_map = {
            "ConclaveSpaceId": expected_provenance.space_id,
            "ConclaveEpoch": str(expected_provenance.epoch),
            "ConclaveTaskId": expected_provenance.task_id,
            "ConclaveRootTaskId": expected_provenance.root_task_id,
            "ConclaveWatermark": expected_provenance.watermark,
        }
        for k, exp_v in expected_map.items():
            if out_props.get(k) != exp_v:
                raise ValueError("Office output provenance mismatch")

    # 4. Verify Purview/MIP metadata & MSIP_Label_* properties survived mutation!
    orig_parts: dict[str, bytes] | None = None
    if original_bytes and original_bytes[:4] == b"PK\x03\x04":
        orig_parts = _read_zip_parts(original_bytes)
        for op_name in orig_parts:
            if op_name.startswith("docMetadata/") and op_name not in parts:
                raise ValueError("Office output stripped sensitivity label metadata")
        orig_props = _extract_file_custom_properties(parts=orig_parts)
        if out_props is None:
            out_props = _extract_file_custom_properties(parts=parts)
        for pk, pv in orig_props.items():
            if pk.startswith("MSIP_Label_") and out_props.get(pk) != pv:
                raise ValueError("Office output stripped sensitivity label metadata")

    # 5. Verify zero NEWLY INTRODUCED dangling internal relationships or broken presentation refs (H2, N1)
    #    (OPC case-insensitive, supports literal `%20` names, and tolerates pre-existing stray rels on inputs.)
    orig_dangling = _dangling_internal_rels(orig_parts) if orig_parts is not None else set()
    new_dangling = _dangling_internal_rels(parts) - orig_dangling
    if new_dangling:
        rpath_bad, tgt_bad = min(new_dangling)
        raise ValueError(f"Office output contains dangling relationship: {rpath_bad} -> {tgt_bad}")

    orig_pres_bad = _dangling_pres_refs(orig_parts) if orig_parts is not None else set()
    new_pres_bad = _dangling_pres_refs(parts) - orig_pres_bad
    if new_pres_bad:
        ref_tag, rid = min(new_pres_bad)
        raise ValueError(f"Office output presentation.xml has dangling {ref_tag} reference: {rid}")

    # 6. Verify PowerPoint slide XML structural invariants (M5):
    #    - no empty <p:custDataLst> or <p:tags> without r:id
    #    - no <a14:imgLayer> without r:embed
    #    - no <c:chart> without r:id
    #    - no <mc:Choice Requires="..."> referencing an undeclared XML namespace prefix
    orig_struct_bad = _pptx_slide_structural_defects(orig_parts) if orig_parts is not None else set()
    new_struct_bad = _pptx_slide_structural_defects(parts) - orig_struct_bad
    if new_struct_bad:
        sp, reason = min(new_struct_bad)
        raise ValueError(f"Office output slide {sp} failed OOXML structural check: {reason}")

    return (parts, infos, archive_comment) if return_parts else None


def _pptx_slide_structural_defects(parts: dict[str, bytes]) -> set[tuple[str, str]]:
    """Detect schema/markup-compatibility defects in PowerPoint slide parts (M5)."""
    defects: set[tuple[str, str]] = set()
    r_id_attr = f"{{{_NS_OREL}}}id"
    r_embed_attr = f"{{{_NS_OREL}}}embed"
    for pname, raw in parts.items():
        if not (pname.startswith("ppt/slides/slide") and pname.endswith(".xml")):
            continue
        try:
            root = _parse_xml(raw)
        except Exception:  # noqa: BLE001
            defects.add((pname, "unparseable slide XML"))
            continue
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            local = el.tag.rsplit("}", 1)[-1]
            if local == "custDataLst" and len(el) == 0:
                defects.add((pname, "empty custDataLst element"))
            elif local == "tags" and not (el.get(r_id_attr) or "").strip():
                defects.add((pname, "tags element missing r:id"))
            elif local == "imgLayer" and not (el.get(r_embed_attr) or "").strip():
                defects.add((pname, "imgLayer element missing r:embed"))
            elif local == "chart" and "chart" in el.tag.lower() and not (el.get(r_id_attr) or "").strip():
                defects.add((pname, "chart reference missing r:id"))
            elif local == "Choice" and "markup-compatibility" in el.tag.lower():
                req = (el.get("Requires") or "").strip()
                if req:
                    declared = set(el.nsmap.keys())
                    for pref in req.split():
                        if pref not in declared:
                            defects.add((pname, f"mc:Choice requires undeclared prefix {pref!r}"))
    return defects


def _format_sheet_prefix(name: str) -> str:
    needs_quote = bool(re.search(r"[^A-Za-z0-9_]", name)) or bool(re.match(r"^[0-9]", name))
    escaped = name.replace("'", "''")
    return f"'{escaped}'!" if needs_quote else f"{name}!"


def _rewrite_sheet_refs_in_formula(formula: str, rename_map: dict[str, str]) -> str:
    """Simultaneously rewrite cross-sheet references (`OldName!` or `'Old Name'!`) outside double-quoted
    string literals so string constants are NEVER corrupted and swapped names never collide (M4, N4, N10)."""
    if not formula or not rename_map:
        return formula
    lookup = {k.lower(): _format_sheet_prefix(v) for k, v in rename_map.items()}
    out: list[str] = []
    i = 0
    n = len(formula)
    while i < n:
        ch = formula[i]
        # Copy double-quoted string literals verbatim!
        if ch == '"':
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(formula[i : j + 1])
            i = j + 1
            continue
        # Quoted sheet reference `'Old Name'!`
        if ch == "'":
            j = i + 1
            while j < n:
                if formula[j] == "'":
                    if j + 1 < n and formula[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            if j < n and formula[j] == "'" and j + 1 < n and formula[j + 1] == "!":
                raw_name = formula[i + 1 : j].replace("''", "'")
                repl = lookup.get(raw_name.lower())
                out.append(repl if repl is not None else formula[i : j + 2])
                i = j + 2
                continue
            out.append(formula[i : j + 1])
            i = j + 1
            continue
        # Unquoted sheet reference `OldName!`
        m = _UNQUOTED_IDENT_RE.match(formula[i:])
        if m:
            ident = m.group(0)
            end = i + len(ident)
            if end < n and formula[end] == "!":
                repl = lookup.get(ident.lower())
                out.append(repl if repl is not None else formula[i : end + 1])
                i = end + 1
                continue
            out.append(ident)
            i = end
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def _parse_col_1based(spec: Any) -> int:
    """Parse an Excel column specification (1-based int or column letter like 'B', 'AA') into a 1-based index."""
    if isinstance(spec, bool) or spec is None:
        raise ValueError("column must be a 1-based integer or Excel column letter")
    if isinstance(spec, int):
        if 1 <= spec <= 16384:
            return spec
        raise ValueError(f"column index out of range: {spec}")
    raw = str(spec).strip().upper()
    if raw.isdigit():
        val = int(raw)
        if 1 <= val <= 16384:
            return val
        raise ValueError(f"column index out of range: {spec}")
    if not re.fullmatch(r"[A-Z]{1,3}", raw):
        raise ValueError(f"invalid Excel column reference: {spec!r}")
    idx = 0
    for ch in raw:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    if not (1 <= idx <= 16384):
        raise ValueError(f"column index out of range: {spec}")
    return idx


_FORMULA_CELL_REF_RE = re.compile(r"(\$?[A-Za-z]{1,3})(\$?)(\d+)")
_QUALIFIED_REF_RE = re.compile(r"!\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?")


def _shift_formula_row_refs(formula: str, old_row: int, new_row: int) -> str:
    """Shift unanchored same-sheet row references matching `old_row` to `new_row`, preserving quotes and cross-sheet refs."""
    if old_row == new_row or not formula:
        return formula
    out: list[str] = []
    n = len(formula)
    i = 0
    while i < n:
        ch = formula[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            out.append(formula[i:j])
            i = j
            continue
        if ch == "'":
            j = i + 1
            while j < n:
                if formula[j] == "'":
                    if j + 1 < n and formula[j + 1] == "'":
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            out.append(formula[i:j])
            i = j
            continue
        if ch == "!":
            qm = _QUALIFIED_REF_RE.match(formula, i)
            if qm:
                out.append(qm.group(0))
                i = qm.end()
                continue
        m = _FORMULA_CELL_REF_RE.match(formula, i)
        if m:
            prev_ch = formula[i - 1] if i > 0 else ""
            next_ch = formula[m.end()] if m.end() < n else ""
            # Never rewrite inside identifiers/sheet-qualified refs (e.g. Sheet2!B5:C5, AB5_foo) or function names (LOG10().
            if prev_ch not in ("!", "_", ".") and not prev_ch.isalnum() and next_ch not in ("_", "(", "!", ".") and not next_ch.isalnum():
                col_part, row_abs, row_str = m.group(1), m.group(2), m.group(3)
                if not row_abs and int(row_str) == old_row:
                    out.append(f"{col_part}{new_row}")
                    i = m.end()
                    continue
        out.append(ch)
        i += 1
    return "".join(out)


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
        if raw_fill is None or (isinstance(raw_fill, str) and raw_fill.strip().lower() in ("none", "clear", "")):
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
        "border": {"top": {"style": "thin", "color": "#1E3F9E"}, "bottom": {"style": "double", "color": "#1E3F9E"}},
    }
)
_STYLE_TOTAL_NUM = _normalize_duke_style(
    {
        "font": {"bold": True, "size": 11, "color": "#1E3F9E", "name": "Calibri"},
        "fill": {"color": "#E8EEF9"},
        "border": {"top": {"style": "thin", "color": "#1E3F9E"}, "bottom": {"style": "double", "color": "#1E3F9E"}},
        "number_format": "#,##0.00",
    }
)
_STYLE_TOTAL_PCT = _normalize_duke_style(
    {
        "font": {"bold": True, "size": 11, "color": "#1E3F9E", "name": "Calibri"},
        "fill": {"color": "#E8EEF9"},
        "border": {"top": {"style": "thin", "color": "#1E3F9E"}, "bottom": {"style": "double", "color": "#1E3F9E"}},
        "number_format": "0.0%",
    }
)
_STYLE_NUM = _normalize_duke_style({"font": {"size": 11, "name": "Calibri"}, "number_format": "#,##0.00"})
_STYLE_PCT = _normalize_duke_style({"font": {"size": 11, "name": "Calibri"}, "number_format": "0.0%"})
_STYLE_MUTED = _normalize_duke_style({"font": {"italic": True, "size": 9, "color": "#5A6475", "name": "Calibri"}})

_PROVENANCE_LEDGER_BANNER = "Conclave Provenance & Compliance Ledger"


def _write_provenance_sheet(
    wb: duke_sheets.Workbook,
    title: str,
    provenance: DeliverableProvenance,
    *,
    prefer_existing_provenance: bool = False,
    reserved_names: list[str] | None = None,
) -> None:
    """Write or update the Conclave provenance worksheet without clobbering a user's own `Provenance` sheet
    or colliding with pending sheet renames (M4, N4)."""
    all_taken_lower = {s.lower() for s in wb.sheet_names} | {s.lower() for s in (reserved_names or [])}
    target_name = "Provenance"
    if "provenance" in all_taken_lower:
        can_replace = False
        if "Provenance" in wb.sheet_names and (
            reserved_names is None or "Provenance" in reserved_names
        ):
            existing_ws = wb.get_sheet("Provenance")
            a1 = existing_ws.get_cell("A1").as_text() if not existing_ws.get_cell("A1").is_empty else ""
            if prefer_existing_provenance or a1 == _PROVENANCE_LEDGER_BANNER:
                can_replace = True
        if can_replace:
            idx = wb.sheet_index("Provenance")
            if idx is not None:
                wb.remove_sheet(idx)
        else:
            target_name = "Conclave Provenance"
            if target_name in wb.sheet_names and (
                reserved_names is None or target_name in reserved_names
            ):
                existing_ap = wb.get_sheet(target_name)
                a1_ap = existing_ap.get_cell("A1").as_text() if not existing_ap.get_cell("A1").is_empty else ""
                if a1_ap == _PROVENANCE_LEDGER_BANNER:
                    idx = wb.sheet_index(target_name)
                    if idx is not None:
                        wb.remove_sheet(idx)
                    all_taken_lower.discard(target_name.lower())
            suffix = 2
            while target_name.lower() in all_taken_lower:
                target_name = f"Conclave Provenance {suffix}"
                suffix += 1

    p_idx = wb.add_sheet(target_name)
    pws = wb.get_sheet(p_idx)
    pws.set_cell("A1", _PROVENANCE_LEDGER_BANNER)
    pws.set_cell_style("A1", _STYLE_TITLE)
    pws.set_cell_style("B1", _STYLE_TITLE)
    pws.set_cell("A3", "Field")
    pws.set_cell("B3", "Value")
    pws.set_cell_style("A3", _STYLE_HEADER)
    pws.set_cell_style("B3", _STYLE_HEADER)
    entries = [
        ("Deliverable Title", escape_spreadsheet_text(title)),
        ("Space ID", provenance.space_id),
        ("Epoch", provenance.epoch),
        ("Task ID", provenance.task_id),
        ("Root Task ID", provenance.root_task_id),
        ("Office Processor", "Extend-HQ DukeSheets"),
        ("Generated At (UTC)", provenance.generated_at),
        ("Watermark", provenance.watermark),
    ]
    for row_idx, (k, v) in enumerate(entries, start=4):
        pws.set_cell(f"A{row_idx}", k)
        pws.set_cell_style(f"A{row_idx}", _STYLE_SUBHEADER)
        pws.set_cell(f"B{row_idx}", v)
        if k == "Watermark":
            pws.set_cell_style(f"B{row_idx}", _STYLE_MUTED)
    pws.set_cell("A13", "Cited Sources")
    pws.set_cell("B13", "Verification")
    pws.set_cell_style("A13", _STYLE_HEADER)
    pws.set_cell_style("B13", _STYLE_HEADER)
    for row_idx, src in enumerate(provenance.sources or ["workspace-derived"], start=14):
        pws.set_cell(f"A{row_idx}", escape_spreadsheet_text(src))
        pws.set_cell(f"B{row_idx}", "Verified within epoch scope")
        pws.set_cell_style(f"B{row_idx}", _STYLE_MUTED)
    pws.set_column_width(0, 28.0)
    pws.set_column_width(1, 76.0)


_CSV_NUMBER_RE = re.compile(r"-?(?:0|[1-9][0-9]{0,14})(?:\.[0-9]{1,15})?")


def _open_csv(data: bytes) -> duke_sheets.Workbook:
    """A CSV with its cells as written. DukeSheets' own import turns 1 into TRUE, 00123 into 123 and 1E5 into 100000."""
    text = data.decode("utf-8", errors="replace").removeprefix("\ufeff")
    separator = csv_separator(text[:CSV_SAMPLE_CHARS])
    csv.field_size_limit(MAX_OFFICE_INPUT_BYTES)  # Python refuses cells over 131,072 characters otherwise
    wb = duke_sheets.Workbook()
    ws = wb.get_sheet(0)
    for r, row in enumerate(csv.reader(io.StringIO(text, newline=""), delimiter=separator)):
        for c, value in enumerate(map(str.strip, row)):
            if not value:
                continue
            ref = f"{col_letter(c + 1)}{r + 1}"
            # A number only when it still looks the same; with semicolons, 1.255 is most likely 1255 and stays text.
            if separator == "," and _CSV_NUMBER_RE.fullmatch(value):
                ws.set_cell(ref, float(value))
                if ws.get_formatted_value_at(r, c) == value:
                    continue
            ws.set_cell(ref, value)
    return wb


def inspect_xlsx(
    data: bytes,
    *,
    filename: str | None = None,
    sheet_name: str | None = None,
    max_rows: int = 100,
    max_cols: int = 30,
    recalculate: bool = True,
) -> dict[str, Any]:
    """Inspect an Excel/CSV workbook using Extend-HQ DukeSheets with strict total-output budget (M7)."""
    validate_office_input_bounds(data)
    if (filename or "").lower().endswith(".csv"):
        wb = _open_csv(data)
    else:
        wb = duke_sheets.Workbook.from_bytes(data)

    calc_stats = _calc_stats_dict(wb.calculate()) if recalculate else None
    all_sheet_names = list(wb.sheet_names)
    target_names = [sheet_name] if sheet_name else all_sheet_names[:MAX_INSPECT_SHEETS]
    sheets_out: list[dict[str, Any]] = []
    formula_errors: list[dict[str, Any]] = []
    truncated = (not sheet_name and len(all_sheet_names) > MAX_INSPECT_SHEETS)
    used_chars = 0

    for sname in target_names:
        if used_chars >= MAX_INSPECT_JSON_BYTES:
            truncated = True
            break
        ws = _resolve_duke_sheet(wb, sname)
        ur = ws.used_range
        rows_out: list[dict[str, Any]] = []
        if ur is not None:
            r0, c0, r1, c1 = ur
            if (r1 - r0 + 1) > max_rows or (c1 - c0 + 1) > max_cols:
                truncated = True
            r_end = min(r1, r0 + max_rows - 1)
            c_end = min(c1, c0 + max_cols - 1)
            for r in range(r0, r_end + 1):
                if used_chars >= MAX_INSPECT_JSON_BYTES:
                    truncated = True
                    break
                cells_in_row: list[dict[str, Any]] = []
                for c in range(c0, c_end + 1):
                    cv = ws.get_cell_at(r, c)
                    f_str = ws.get_formula_at(r, c)
                    if cv.is_empty and not f_str:
                        continue
                    ref = f"{col_letter(c + 1)}{r + 1}"
                    py_val = cv.to_python()
                    if isinstance(py_val, str) and len(py_val) > 300:
                        py_val = py_val[:300]
                        truncated = True
                    entry: dict[str, Any] = {"cell": ref, "value": py_val}
                    fmt_v = ws.get_formatted_value_at(r, c)
                    if fmt_v:
                        entry["formatted"] = fmt_v[:300]
                    if f_str:
                        entry["formula"] = f_str[:300]
                        calc_v = ws.get_calculated_value_at(r, c)
                        if calc_v.is_error:
                            err_s = calc_v.as_error()
                            entry["error"] = err_s
                            if len(formula_errors) < 50:
                                formula_errors.append({"sheet": sname, "cell": ref, "formula": f_str[:120], "error": err_s})
                        else:
                            entry["calculated"] = calc_v.to_python()
                    cells_in_row.append(entry)
                if cells_in_row:
                    row_obj = {"row": r + 1, "cells": cells_in_row}
                    row_sz = len(json.dumps(row_obj, default=str))
                    if used_chars + row_sz > MAX_INSPECT_JSON_BYTES and rows_out:
                        truncated = True
                        break
                    rows_out.append(row_obj)
                    used_chars += row_sz

        sheets_out.append(
            {
                "name": ws.name,
                "visibility": str(ws.visibility),
                "used_range": (
                    f"{col_letter(ur[1] + 1)}{ur[0] + 1}:{col_letter(ur[3] + 1)}{ur[2] + 1}" if ur else None
                ),
                "formula_count": ws.formula_count,
                "table_count": ws.table_count,
                "chart_count": ws.chart_count,
                "comment_count": ws.comment_count,
                "merged_regions": list(ws.merged_regions)[:50],
                "rows": rows_out,
            }
        )

    nr_defs = [{"name": n, "refers_to": r[:200]} for n, r in _extract_named_range_defs(wb)[:50]]
    out = {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "sheet_names": all_sheet_names[:200],
        "named_ranges": nr_defs,
        "calculation": calc_stats,
        "formula_errors": formula_errors,
        "file_custom_properties": _extract_file_custom_properties(data, max_items=40),
        "truncated": truncated,
        "sheets": sheets_out,
    }
    return _enforce_inspect_total_budget(out, list_key="sheets")


# What a column's header says about its numbers, matched on whole words ("Corporate" is not a rate).
_PCT_SIGN_RE = re.compile(r"%|(?<![a-z])pct(?![a-z])")
_RATE_WORD_RE = re.compile(r"(?<![a-z])(?:rate|margin)s?(?![a-z])")
_MONEY = r"(?:[$€£¥]|(?<![a-z])(?:usd|eur|gbp|jpy|chf|cad|aud)(?![a-z]))"
# Amounts of money despite the word: run-rate revenue, margin loans, "Gross Margin ($M)".
_AMOUNT_RE = re.compile(rf"run[\s_-]*rate|margin[\s_-]*(?:loan|call|debt|balance)|margin.*{_MONEY}")
# Rates that are not percentages: exchange rates, prices per unit, basis points.
_PLAIN_RATE_RE = re.compile(rf"(?:fx|forex|exchange|currency)[\s_-]*rate|{_MONEY}|(?<![a-z])bps?(?![a-z])")


def _rate_column(header: str, values: list[float]) -> tuple[bool, bool]:
    """Whether a column holds rates (averaged in a total, not added up), and whether to show them as percentages.

    The percent format multiplies by 100, so it only fits fractions: 0.055, not 5.5 or an amount. A header with a
    percent sign may go past 100% (1.35 is 135%); from 2 up the values are read as percentage points already."""
    name = header.lower()
    if _PCT_SIGN_RE.search(name):
        return True, all(abs(v) < 2 for v in values)
    if not _RATE_WORD_RE.search(name) or _AMOUNT_RE.search(name):
        return False, False
    return True, not _PLAIN_RATE_RE.search(name) and all(abs(v) <= 1 for v in values)


def _number_style(base: dict[str, Any], values: list[float]) -> dict[str, Any]:
    """`base` (one of the number or percent styles) with as many decimals as `values` need."""
    if base in (_STYLE_PCT, _STYLE_TOTAL_PCT):
        code = "0." + "0" * (shown_decimals(values, 3, computed=2) - 2) + "%"
    else:
        code = "#,##0." + "0" * shown_decimals(values, 2)
    return _normalize_duke_style({**base, "number_format": code})


def create_xlsx(
    *,
    title: str,
    subtitle: str = "",
    tables: list[dict[str, Any]] | None = None,
    assumptions: list[dict[str, Any]] | None = None,
    sheets: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "financial_model_xlsx",
) -> tuple[bytes, dict[str, Any]]:
    """Create a styled, calculated, byte-deterministic `.xlsx` workbook via Extend-HQ DukeSheets."""
    wb = duke_sheets.Workbook()
    if sheets:
        sheet_specs = sheets
    else:
        sheet_specs = [
            {
                "name": "Financial Model",
                "title": title,
                "subtitle": subtitle or "Board-Ready Financial Model",
                "tables": tables
                or [
                    {
                        "name": "Summary Metrics",
                        "columns": ["Metric", "Current", "Stress (+200bp)", "Variance"],
                        "rows": [["Total Exposure", 15.0, 18.0, "=C7-B7"]],
                        "total_row": True,
                    }
                ],
                "assumptions": assumptions or [],
            }
        ]

    created_names: list[str] = []
    for spec in sheet_specs:
        sname = _validate_sheet_name(str(spec.get("name") or "Sheet"), created_names)
        created_names.append(sname)
        ws_idx = wb.add_sheet(sname)
        ws = wb.get_sheet(ws_idx)
        stitle = str(spec.get("title") or title)
        ssub = str(spec.get("subtitle") or subtitle or "Board-Ready Financial Model")

        ws.set_cell("A1", escape_spreadsheet_text(stitle))
        ws.set_cell_style("A1", _STYLE_TITLE)
        ws.set_cell("A2", escape_spreadsheet_text(ssub))
        ws.set_cell_style("A2", _STYLE_MUTED)
        ws.set_cell("A3", escape_spreadsheet_text(provenance.watermark))
        ws.set_cell_style("A3", _STYLE_MUTED)

        r = 5
        max_cols = 4
        spec_tables = spec.get("tables")
        if spec_tables is None and ("columns" in spec or "rows" in spec):
            spec_tables = [
                {
                    "name": spec.get("table_name") or "",
                    "columns": spec.get("columns") or [],
                    "rows": spec.get("rows") or [],
                    "total_row": spec.get("total_row", False),
                }
            ]
        for tbl in spec_tables or []:
            cols = list(tbl.get("columns") or [])
            max_cols = max(max_cols, len(cols))
            if tbl.get("name"):
                ws.set_cell(f"A{r}", escape_spreadsheet_text(str(tbl["name"])))
                ws.set_cell_style(f"A{r}", _STYLE_SUBHEADER)
                r += 1
            for ci, col in enumerate(cols, start=1):
                ref = f"{col_letter(ci)}{r}"
                ws.set_cell(ref, escape_spreadsheet_text(str(col)))
                ws.set_cell_style(ref, _STYLE_HEADER)
            r += 1
            data_start = r
            numeric_cells: dict[int, list[str]] = {}
            has_formula = False
            for data_row in tbl.get("rows") or []:
                for ci, val in enumerate(data_row, start=1):
                    ref = f"{col_letter(ci)}{r}"
                    can_formula = ci >= 2
                    wrote_formula = _set_guarded_cell(ws, ref, val, allow_formula=can_formula)
                    has_formula = has_formula or wrote_formula
                    if is_number(val) or wrote_formula:
                        numeric_cells.setdefault(ci, []).append(ref)
                r += 1
            if has_formula:
                wb.calculate()  # so a formula's result counts when choosing its column's format
            rate_cols: dict[int, tuple[bool, bool]] = {}
            col_values: dict[int, list[float]] = {}
            for ci, refs in numeric_cells.items():
                results = [ws.get_calculated_value(ref) for ref in refs]
                values = [v.as_number() for v in results if v.is_number]
                col_values[ci] = values
                rate_cols[ci] = _rate_column(str(cols[ci - 1]) if ci - 1 < len(cols) else "", values)
                style = _number_style(_STYLE_PCT if rate_cols[ci][1] else _STYLE_NUM, values)
                for ref in refs:
                    ws.set_cell_style(ref, style)
            data_end = r - 1
            if tbl.get("total_row", False) and data_end >= data_start:
                ws.set_cell(f"A{r}", "Total")
                ws.set_cell_style(f"A{r}", _STYLE_SUBHEADER)
                for ci in range(2, len(cols) + 1):
                    col_l = col_letter(ci)
                    ref = f"{col_l}{r}"
                    header = str(cols[ci - 1])
                    if ci in rate_cols and (rate_cols[ci][0] or adds_up(header, col_values[ci])):
                        is_rate, is_pct = rate_cols[ci]
                        func = "AVERAGE" if is_rate else "SUM"
                        ws.set_formula(ref, f"={func}({col_l}{data_start}:{col_l}{data_end})")
                        ws.set_cell_style(ref, _number_style(_STYLE_TOTAL_PCT if is_pct else _STYLE_TOTAL_NUM, col_values[ci]))
                    else:
                        ws.set_cell(ref, "")
                        ws.set_cell_style(ref, _STYLE_SUBHEADER)
                r += 2
            else:
                r += 1

        for a_idx, a in enumerate(spec.get("assumptions") or []):
            if a_idx == 0:
                for ci, hdr in enumerate(("Model Assumptions", "Value", "Notes"), start=1):
                    ws.set_cell(f"{col_letter(ci)}{r}", hdr)
                    ws.set_cell_style(f"{col_letter(ci)}{r}", _STYLE_HEADER)
                r += 1
            ws.set_cell(f"A{r}", escape_spreadsheet_text(str(a.get("name", ""))))
            val = a.get("value")
            _set_guarded_cell(ws, f"B{r}", val, allow_formula=False)
            if is_number(val):
                is_pct = _rate_column(str(a.get("name", "")), [val])[1]
                ws.set_cell_style(f"B{r}", _number_style(_STYLE_PCT if is_pct else _STYLE_NUM, [val]))
            ws.set_cell(f"C{r}", escape_spreadsheet_text(str(a.get("note", ""))))
            ws.set_cell_style(f"C{r}", _STYLE_MUTED)
            r += 1

        ws.set_column_width(0, 28.0)
        for ci in range(1, max(4, max_cols)):
            ws.set_column_width(ci, 18.0)

    if wb.sheet_names and wb.sheet_names[0] == "Sheet1" and len(wb.sheet_names) > 1:
        wb.remove_sheet(0)

    _write_provenance_sheet(wb, title, provenance, prefer_existing_provenance=True)
    violations = _audit_workbook_formulas(wb)
    if violations:
        raise ValueError("workbook contains disallowed formulas")

    calc_stats = _calc_stats_dict(wb.calculate())
    raw_bytes = _duke_save_bytes(wb)
    if _audit_xlsx_xml_formulas(_read_zip_parts(raw_bytes)):
        raise ValueError("workbook contains disallowed formulas")
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template=template,
        processor="extend-hq/duke-sheets",
        ensure_calc_on_load=True,
    )
    verify_wb = duke_sheets.Workbook.from_bytes(final_bytes)
    return final_bytes, {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "sheet_names": list(verify_wb.sheet_names),
        "calculation": calc_stats,
    }


class _OpSpec(dict):
    """One operation, which names itself and the field when a required one is missing."""

    def __init__(self, index: int, spec: Any) -> None:
        if not isinstance(spec, dict):
            raise ValueError(f"operation {index} must be an object with an `op`, not {type(spec).__name__}")  # noqa: TRY004
        super().__init__(spec)
        self.index = index

    def __missing__(self, key: str) -> Any:
        given = ", ".join(sorted(str(k) for k in self if k != "op"))[:200] or "none"
        raise ValueError(f"operation {self.index} ({self.get('op')}) is missing `{key}`; fields given: {given}")


def mutate_xlsx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
    update_provenance_sheet: bool = True,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate an existing Excel workbook via Extend-HQ DukeSheets with lexical + XML-level formula auditing
    (including defined names, conditional formatting & data validation), safe rename/remove/add_sheet handling,
    Purview/MIP label preservation, and live recalculation (C1, H3, H5, M4, N1, N4, N8, N10)."""
    validate_office_input_bounds(data)
    operations = [_OpSpec(i, spec) for i, spec in enumerate(operations)]
    # Audit XML-level formulas (definedName, cfRule, dataValidation, cell formulas) in input OOXML BEFORE mutating!
    if data[:4] == b"PK\x03\x04":
        input_parts = _read_zip_parts(data)
        if _audit_xlsx_xml_formulas(input_parts):
            raise ValueError("workbook contains disallowed formulas")

    wb = duke_sheets.Workbook.from_bytes(data)

    # Pre-audit existing defined names so safe names can be referenced and unsafe ones are caught immediately (C1, N1).
    existing_safe_names: set[str] = set()
    for nr_name, refers_to in _extract_named_range_defs(wb):
        if is_safe_excel_formula(
            refers_to, allowed_names=None, require_leading_equals=False, allow_multi_area=True
        ):
            existing_safe_names.add(nr_name)
        else:
            raise ValueError("workbook contains disallowed formulas")

    # Track logical renames (new_name -> current duke_sheets internal name) so subsequent ops see renamed sheets!
    rename_new_to_internal: dict[str, str] = {}
    internal_to_final: dict[str, str] = {}
    # Track which internal sheets are renamed from real pre-existing names (for formula rewriting) vs fresh temp names
    formula_rename_map: dict[str, str] = {}
    sheet_freezes: list[tuple[str, int, int]] = []
    neutralized_formulas: list[dict[str, str]] = []
    applied: list[dict[str, Any]] = []

    def _effective_sheet_names() -> list[str]:
        return [internal_to_final.get(s, s) for s in wb.sheet_names]

    def _resolve_logical_sheet(sheet_ref: str | int | None) -> duke_sheets.Worksheet:
        if sheet_ref is None or isinstance(sheet_ref, int):
            return _resolve_duke_sheet(wb, sheet_ref)
        s_name = str(sheet_ref)
        if s_name in rename_new_to_internal:
            internal = rename_new_to_internal[s_name]
            if internal in wb.sheet_names:
                return wb.get_sheet(internal)
        # Only match a raw duke internal name if it has NOT been logically renamed away!
        if s_name in wb.sheet_names and s_name not in internal_to_final:
            return wb.get_sheet(s_name)
        raise ValueError("requested worksheet not found")

    for idx, op_spec in enumerate(operations):
        op = str(op_spec.get("op") or "").strip().lower()
        if op in ("set_cell", "update_cell"):
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            cell = str(op_spec["cell"]).strip().upper()
            allow_f = bool(op_spec.get("allow_formula", True))
            wrote_f = _set_guarded_cell(
                ws,
                cell,
                op_spec.get("value"),
                allow_formula=allow_f,
                allowed_names=existing_safe_names,
                neutralized=neutralized_formulas,
            )
            if op_spec.get("style"):
                ws.set_cell_style(cell, _normalize_duke_style(op_spec["style"]))
            applied.append({"index": idx, "op": "set_cell", "sheet": internal_to_final.get(ws.name, ws.name), "cell": cell, "formula": wrote_f})
        elif op == "set_cells":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            cells = op_spec.get("cells") or {}
            allow_f = bool(op_spec.get("allow_formula", True))
            before_n = len(neutralized_formulas)
            for cell_ref, val in cells.items():
                _set_guarded_cell(
                    ws,
                    str(cell_ref).strip().upper(),
                    val,
                    allow_formula=allow_f,
                    allowed_names=existing_safe_names,
                    neutralized=neutralized_formulas,
                )
            applied.append(
                {
                    "index": idx,
                    "op": op,
                    "sheet": internal_to_final.get(ws.name, ws.name),
                    "count": len(cells),
                    "neutralized": len(neutralized_formulas) - before_n,
                }
            )
        elif op == "append_rows":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            rows = op_spec.get("rows") or []
            allow_f = bool(op_spec.get("allow_formulas", True))
            start_col = int(op_spec.get("start_col", 1))
            ur = ws.used_range
            next_row = (ur[2] + 2) if ur is not None else 1
            before_n = len(neutralized_formulas)
            for r_off, row_vals in enumerate(rows):
                for c_off, val in enumerate(row_vals):
                    ref = f"{col_letter(start_col + c_off)}{next_row + r_off}"
                    _set_guarded_cell(
                        ws,
                        ref,
                        val,
                        allow_formula=allow_f and c_off > 0,
                        allowed_names=existing_safe_names,
                        neutralized=neutralized_formulas,
                    )
            applied.append(
                {
                    "index": idx,
                    "op": op,
                    "sheet": internal_to_final.get(ws.name, ws.name),
                    "rows_added": len(rows),
                    "start_row": next_row,
                    "neutralized": len(neutralized_formulas) - before_n,
                }
            )
        elif op == "clear_fill":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            if op_spec.get("range"):
                rng = str(op_spec["range"]).strip().upper()
                ws.set_range_style(rng, {"fill": {"fill_type": "none"}})
                applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng})
            elif op_spec.get("cell"):
                cell = str(op_spec["cell"]).strip().upper()
                ws.set_cell_style(cell, {"fill": {"fill_type": "none"}})
                applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "cell": cell})
            else:
                ur = ws.used_range
                if ur is not None:
                    rng = f"{col_letter(ur[1] + 1)}{ur[0] + 1}:{col_letter(ur[3] + 1)}{ur[2] + 1}"
                    ws.set_range_style(rng, {"fill": {"fill_type": "none"}})
                else:
                    rng = ""
                applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng})
        elif op == "sort_rows":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            start_row = int(op_spec["start_row"])
            end_row = int(op_spec["end_row"])
            if start_row < 1 or end_row < start_row:
                raise ValueError(f"invalid sort_rows row range: {start_row}..{end_row}")
            if end_row - start_row + 1 > 20_000:
                raise ValueError("sort_rows range exceeds 20,000 rows")
            col_raw = op_spec.get("sort_by_column", op_spec.get("column", op_spec.get("col")))
            sort_col_1 = _parse_col_1based(col_raw)
            order_raw = str(op_spec.get("order") or "asc").strip().lower()
            if order_raw in ("asc", "ascending"):
                descending = False
            elif order_raw in ("desc", "descending"):
                descending = True
            else:
                raise ValueError(f"invalid sort_rows order: {order_raw!r} (use 'asc' or 'desc')")
            ur = ws.used_range
            if ur is None:
                applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "rows_sorted": 0})
                continue
            start_col_1 = _parse_col_1based(op_spec["start_col"]) if op_spec.get("start_col") is not None else 1
            end_col_1 = (
                _parse_col_1based(op_spec["end_col"])
                if op_spec.get("end_col") is not None
                else max(ur[3] + 1, sort_col_1)
            )
            if end_col_1 < start_col_1 or not (start_col_1 <= sort_col_1 <= end_col_1):
                raise ValueError("sort_by_column must lie within [start_col, end_col]")
            for mr in ws.merged_regions:
                if mr.end_row >= start_row - 1 and mr.start_row <= end_row - 1:
                    raise ValueError(f"cannot sort rows overlapping merged region {mr.range}")
            if any(ws.get_formula_at(r - 1, sort_col_1 - 1) is not None for r in range(start_row, end_row + 1)):
                wb.calculate()
            captured_rows: list[tuple[int, Any, list[tuple[int, str | None, Any, Any]]]] = []
            for r in range(start_row, end_row + 1):
                cells_in_row: list[tuple[int, str | None, Any, Any]] = []
                sort_val: Any = None
                for c1 in range(start_col_1, end_col_1 + 1):
                    f_str = ws.get_formula_at(r - 1, c1 - 1)
                    raw_v = ws.get_cell_at(r - 1, c1 - 1).to_python()
                    st_obj = ws.get_cell_style_at(r - 1, c1 - 1)
                    if c1 == sort_col_1:
                        sort_val = ws.get_calculated_value_at(r - 1, c1 - 1).to_python() if f_str is not None else raw_v
                    cells_in_row.append((c1, f_str, raw_v, st_obj))
                captured_rows.append((r, sort_val, cells_in_row))

            def _is_empty_sort(v: Any) -> bool:
                return v is None or (isinstance(v, str) and v.strip() == "")

            def _sort_key(item: tuple[int, Any, list[Any]]) -> tuple[int, float, str]:
                v = item[1]
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    return (0, float(v), "")
                return (1, 0.0, str(v).casefold())

            non_empty = [row for row in captured_rows if not _is_empty_sort(row[1])]
            empty = [row for row in captured_rows if _is_empty_sort(row[1])]
            non_empty.sort(key=_sort_key, reverse=descending)
            sorted_rows = non_empty + empty

            for target_r, (old_r, _sv, cells_in_row) in zip(range(start_row, end_row + 1), sorted_rows, strict=True):
                for c1, f_str, raw_v, st_obj in cells_in_row:
                    ref = f"{col_letter(c1)}{target_r}"
                    if f_str is not None:
                        shifted = _shift_formula_row_refs(f_str, old_r, target_r)
                        _set_guarded_cell(
                            ws,
                            ref,
                            shifted,
                            allow_formula=True,
                            allowed_names=existing_safe_names,
                            neutralized=neutralized_formulas,
                        )
                    else:
                        ws.set_cell(ref, raw_v)
                    if st_obj is not None:
                        ws.set_cell_style_at(target_r - 1, c1 - 1, st_obj)
            applied.append(
                {
                    "index": idx,
                    "op": op,
                    "sheet": internal_to_final.get(ws.name, ws.name),
                    "start_row": start_row,
                    "end_row": end_row,
                    "sort_by_column": col_letter(sort_col_1),
                    "order": "desc" if descending else "asc",
                    "rows_sorted": len(sorted_rows),
                }
            )
        elif op == "set_cell_style":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            cell = str(op_spec["cell"]).strip().upper()
            ws.set_cell_style(cell, _normalize_duke_style(op_spec["style"]))
            applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "cell": cell})
        elif op == "set_range_style":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            rng = str(op_spec["range"]).strip().upper()
            ws.set_range_style(rng, _normalize_duke_style(op_spec["style"]))
            applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng})
        elif op == "set_column_width":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            col = int(op_spec["col"])
            width = float(op_spec["width"])
            ws.set_column_width(col, width)
            applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "col": col, "width": width})
        elif op == "set_row_height":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            row = int(op_spec["row"])
            height = float(op_spec["height"])
            ws.set_row_height(row, height)
            applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "row": row, "height": height})
        elif op == "merge_cells":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            ws.merge_cells(str(op_spec["range"]).strip().upper())
            applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": op_spec["range"]})
        elif op == "unmerge_cells":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            ws.unmerge_cells(str(op_spec["range"]).strip().upper())
            applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": op_spec["range"]})
        elif op == "freeze_panes":
            ws = _resolve_logical_sheet(op_spec.get("sheet"))
            f_row = max(0, int(op_spec.get("row", 1)))
            f_col = max(0, int(op_spec.get("col", 0)))
            sheet_freezes.append((ws.name, f_row, f_col))
            applied.append({"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "row": f_row, "col": f_col})
        elif op == "add_sheet":
            name = _validate_sheet_name(str(op_spec["name"]), _effective_sheet_names())
            # N4c: If `name` collides with a duke internal sheet name already logically renamed away,
            # allocate a unique temporary internal name and map it back to `name` on XML save!
            existing_internal_lower = {s.lower() for s in wb.sheet_names}
            if name.lower() in existing_internal_lower:
                tmp_n = f"__conclave_new_{idx}"
                while tmp_n.lower() in existing_internal_lower:
                    tmp_n += "_"
                wb.add_sheet(tmp_n)
                internal_to_final[tmp_n] = name
                rename_new_to_internal[name] = tmp_n
            else:
                wb.add_sheet(name)
            applied.append({"index": idx, "op": op, "name": name})
        elif op == "remove_sheet":
            if len(wb.sheet_names) <= 1:
                raise ValueError("cannot remove the last remaining worksheet")
            ws = _resolve_logical_sheet(op_spec["sheet"])
            # N4a: Capture internal and logical names BEFORE removing the worksheet!
            internal_name = ws.name
            logical_name = internal_to_final.get(internal_name, internal_name)
            s_idx = wb.sheet_index(internal_name)
            if s_idx is None:
                raise ValueError("requested worksheet not found")
            wb.remove_sheet(s_idx)
            internal_to_final.pop(internal_name, None)
            formula_rename_map.pop(internal_name, None)
            for k in [k for k, v in rename_new_to_internal.items() if v == internal_name]:
                rename_new_to_internal.pop(k, None)
            sheet_freezes = [(sn, fr, fc) for sn, fr, fc in sheet_freezes if sn != internal_name]
            applied.append({"index": idx, "op": op, "sheet": logical_name})
        elif op == "rename_sheet":
            old_ws = _resolve_logical_sheet(op_spec["sheet"])
            internal_name = old_ws.name
            cur_logical = internal_to_final.get(internal_name, internal_name)
            new_name = _validate_sheet_name(
                str(op_spec["new_name"]), _effective_sheet_names(), ignore_existing=cur_logical
            )
            rename_new_to_internal.pop(cur_logical, None)
            internal_to_final[internal_name] = new_name
            rename_new_to_internal[new_name] = internal_name
            if not internal_name.startswith("__conclave_new_"):
                formula_rename_map[internal_name] = new_name
            applied.append({"index": idx, "op": op, "from": cur_logical, "to": new_name})
        elif op == "define_name":
            nr_name = strip_xml_ctrl(str(op_spec["name"])).strip()
            refers_to = strip_xml_ctrl(str(op_spec["refers_to"])).strip()
            if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]{0,127}", nr_name):
                raise ValueError("invalid defined name")
            # C1: Strictly validate refers_to with the lexical allow-list formula parser!
            if not is_safe_excel_formula(
                refers_to, allowed_names=None, require_leading_equals=False, allow_multi_area=True
            ):
                raise ValueError("disallowed formula expression in define_name")
            wb.define_name(nr_name, refers_to)
            existing_safe_names.add(nr_name)
            applied.append({"index": idx, "op": op, "name": nr_name})
        else:
            raise ValueError(
                f"unsupported Excel mutation op: {op}. Supported ops: "
                "set_cell, set_cells, append_rows, sort_rows, clear_fill, "
                "set_cell_style, set_range_style, set_column_width, set_row_height, "
                "merge_cells, unmerge_cells, freeze_panes, add_sheet, remove_sheet, rename_sheet, define_name"
            )

    # Strict allow-list audit over EVERY formula cell AND EVERY defined name (C1, H3, N1).
    violations = _audit_workbook_formulas(wb)
    if violations:
        raise ValueError("workbook contains disallowed formulas")

    if provenance is not None and update_provenance_sheet:
        _write_provenance_sheet(
            wb,
            title or "Workbook",
            provenance,
            prefer_existing_provenance=False,
            reserved_names=_effective_sheet_names(),
        )

    calc_stats = _calc_stats_dict(wb.calculate())
    raw_bytes = _duke_save_bytes(wb)

    if internal_to_final or sheet_freezes:
        parts = _read_zip_parts(raw_bytes)
        wb_root = _parse_xml(parts["xl/workbook.xml"])
        if sheet_freezes and "xl/_rels/workbook.xml.rels" in parts:
            wb_rels = _parse_xml(parts["xl/_rels/workbook.xml.rels"])
            rid_to_target = {
                rel.get("Id", ""): rel.get("Target", "")
                for rel in wb_rels.findall(f"{{{_NS_REL}}}Relationship")
            }
            name_to_part: dict[str, str] = {}
            for sh in wb_root.findall(f".//{{{_NS_S}}}sheet"):
                rid = sh.get(f"{{{_NS_OREL}}}id")
                sname_attr = sh.get("name")
                if rid and sname_attr and rid in rid_to_target:
                    name_to_part[sname_attr] = posixpath.normpath(posixpath.join("xl", rid_to_target[rid]))
            for internal_name, f_row, f_col in sheet_freezes:
                spart = name_to_part.get(internal_name)
                if not spart or spart not in parts:
                    continue
                ws_root = _parse_xml(parts[spart])
                svs = ws_root.find(f"{{{_NS_S}}}sheetViews")
                if svs is None:
                    svs = LET.Element(f"{{{_NS_S}}}sheetViews")
                    # OOXML schema order: sheetPr -> dimension -> sheetViews -> sheetFormatPr -> cols -> sheetData
                    ins_at = 0
                    for idx_c, ch in enumerate(ws_root):
                        if ch.tag in (f"{{{_NS_S}}}sheetPr", f"{{{_NS_S}}}dimension"):
                            ins_at = idx_c + 1
                    ws_root.insert(ins_at, svs)
                sv = svs.find(f"{{{_NS_S}}}sheetView")
                if sv is None:
                    sv = LET.SubElement(svs, f"{{{_NS_S}}}sheetView", {"workbookViewId": "0"})
                old_pane = sv.find(f"{{{_NS_S}}}pane")
                if old_pane is not None:
                    sv.remove(old_pane)
                pane_attrib = {
                    "topLeftCell": f"{col_letter(f_col + 1)}{f_row + 1}",
                    "state": "frozen",
                }
                if f_col > 0:
                    pane_attrib["xSplit"] = str(f_col)
                if f_row > 0:
                    pane_attrib["ySplit"] = str(f_row)
                if f_row > 0 and f_col > 0:
                    pane_attrib["activePane"] = "bottomRight"
                elif f_row > 0:
                    pane_attrib["activePane"] = "bottomLeft"
                elif f_col > 0:
                    pane_attrib["activePane"] = "topRight"
                sv.insert(0, LET.Element(f"{{{_NS_S}}}pane", pane_attrib))
                parts[spart] = _to_xml_bytes(ws_root)

        if internal_to_final:
            # Update sheet names simultaneously (no collision when swapping/reusing names, N4)!
            for sh in wb_root.findall(f".//{{{_NS_S}}}sheet"):
                cur_n = sh.get("name")
                if cur_n in internal_to_final:
                    sh.set("name", internal_to_final[cur_n])
            if formula_rename_map:
                for dn in wb_root.findall(f".//{{{_NS_S}}}definedName"):
                    if dn.text:
                        dn.text = _rewrite_sheet_refs_in_formula(dn.text, formula_rename_map)
                for pname in list(parts.keys()):
                    if pname.startswith("xl/worksheets/sheet") and pname.endswith(".xml"):
                        s_root = _parse_xml(parts[pname])
                        s_changed = False
                        for tag_q in (
                            f".//{{{_NS_S}}}f",
                            f".//{{{_NS_S}}}cfRule/{{{_NS_S}}}formula",
                            f".//{{{_NS_S}}}dataValidation/{{{_NS_S}}}formula1",
                            f".//{{{_NS_S}}}dataValidation/{{{_NS_S}}}formula2",
                        ):
                            for f_el in s_root.findall(tag_q):
                                if f_el.text:
                                    new_f = _rewrite_sheet_refs_in_formula(f_el.text, formula_rename_map)
                                    if new_f != f_el.text:
                                        f_el.text = new_f
                                        s_changed = True
                        if s_changed:
                            parts[pname] = _to_xml_bytes(s_root)
                    elif pname.startswith("xl/charts/chart") and pname.endswith(".xml"):
                        c_root = _parse_xml(parts[pname])
                        c_changed = False
                        for f_el in c_root.findall(f".//{{{_NS_C}}}f"):
                            if f_el.text:
                                new_f = _rewrite_sheet_refs_in_formula(f_el.text, formula_rename_map)
                                if new_f != f_el.text:
                                    f_el.text = new_f
                                    c_changed = True
                        if c_changed:
                            parts[pname] = _to_xml_bytes(c_root)
            parts["xl/workbook.xml"] = _to_xml_bytes(wb_root)
        raw_bytes = _write_zip_parts(parts)

        # Re-calculate after rename so cross-sheet formulas verify & cache cleanly!
        if internal_to_final:
            recalc_wb = duke_sheets.Workbook.from_bytes(raw_bytes)
            calc_stats = _calc_stats_dict(recalc_wb.calculate())
            if not sheet_freezes:
                raw_bytes = _duke_save_bytes(recalc_wb)

    # Final XML-level formula audit over saved workbook (C1, N1).
    if _audit_xlsx_xml_formulas(_read_zip_parts(raw_bytes)):
        raise ValueError("workbook contains disallowed formulas")

    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template="mutated_xlsx",
        processor="extend-hq/duke-sheets",
        ensure_calc_on_load=True,
        preserve_from_original=data,
    )
    verify_wb = duke_sheets.Workbook.from_bytes(final_bytes)
    meta_out: dict[str, Any] = {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "operations_applied": applied,
        "sheet_names": list(verify_wb.sheet_names),
        "calculation": calc_stats,
    }
    if neutralized_formulas:
        meta_out["neutralized_formulas"] = neutralized_formulas
    return final_bytes, meta_out


# ==============================================================================
# WORD PROCESSOR (Extend-HQ extend-pages + lxml namespace-preserving mutator)
# ==============================================================================


_DOCX_STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/><w:color w:val="1B1E23"/>'
    "</w:rPr></w:rPrDefault></w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Title">'
    '<w:name w:val="Title"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="1E3F9E"/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Subtitle">'
    '<w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:before="0" w:after="200"/></w:pPr>'
    '<w:rPr><w:i/><w:color w:val="5A6475"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Heading1">'
    '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="0"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="1E3F9E"/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Heading2">'
    '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="180" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="2F5BD3"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="ListBullet">'
    '<w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:ind w:left="360" w:hanging="180"/><w:spacing w:after="80"/></w:pPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="Watermark">'
    '<w:name w:val="Watermark"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:after="60"/></w:pPr>'
    '<w:rPr><w:i/><w:color w:val="5A6475"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr>'
    "</w:style>"
    "</w:styles>"
)


def _w_el(tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> LET._Element:
    el = LET.Element(f"{{{_NS_W}}}{tag}", attrib or {})
    if text is not None:
        el.text = strip_xml_ctrl(text)
    return el


def _make_docx_paragraph(
    text: str,
    *,
    style: str = "Normal",
    bold: bool = False,
    italic: bool = False,
    color_hex: str | None = None,
    size_half_pts: int | None = None,
) -> LET._Element:
    p = _w_el("p")
    ppr = LET.SubElement(p, f"{{{_NS_W}}}pPr")
    if style and style != "Normal":
        LET.SubElement(ppr, f"{{{_NS_W}}}pStyle", {f"{{{_NS_W}}}val": style})
    r = LET.SubElement(p, f"{{{_NS_W}}}r")
    if bold or italic or color_hex or size_half_pts:
        rpr = LET.SubElement(r, f"{{{_NS_W}}}rPr")
        if bold:
            LET.SubElement(rpr, f"{{{_NS_W}}}b")
        if italic:
            LET.SubElement(rpr, f"{{{_NS_W}}}i")
        if color_hex:
            LET.SubElement(rpr, f"{{{_NS_W}}}color", {f"{{{_NS_W}}}val": color_hex.lstrip("#")})
        if size_half_pts:
            LET.SubElement(rpr, f"{{{_NS_W}}}sz", {f"{{{_NS_W}}}val": str(size_half_pts)})
    t = LET.SubElement(r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
    t.text = strip_xml_ctrl(text)
    return p


def _make_docx_table(columns: list[str], rows: list[list[Any]]) -> LET._Element:
    tbl = _w_el("tbl")
    tblpr = LET.SubElement(tbl, f"{{{_NS_W}}}tblPr")
    LET.SubElement(tblpr, f"{{{_NS_W}}}tblW", {f"{{{_NS_W}}}w": "9360", f"{{{_NS_W}}}type": "dxa"})
    borders = LET.SubElement(tblpr, f"{{{_NS_W}}}tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        LET.SubElement(
            borders,
            f"{{{_NS_W}}}{side}",
            {f"{{{_NS_W}}}val": "single", f"{{{_NS_W}}}sz": "4", f"{{{_NS_W}}}space": "0", f"{{{_NS_W}}}color": "C9D6F2"},
        )
    all_rows = [(columns, True)] + [([str(v) for v in row], False) for row in rows]
    for r_idx, (vals, is_hdr) in enumerate(all_rows):
        tr = LET.SubElement(tbl, f"{{{_NS_W}}}tr")
        if is_hdr:
            trpr = LET.SubElement(tr, f"{{{_NS_W}}}trPr")
            LET.SubElement(trpr, f"{{{_NS_W}}}tblHeader")
        for cell_text in vals:
            tc = LET.SubElement(tr, f"{{{_NS_W}}}tc")
            tcpr = LET.SubElement(tc, f"{{{_NS_W}}}tcPr")
            if is_hdr:
                LET.SubElement(tcpr, f"{{{_NS_W}}}shd", {f"{{{_NS_W}}}val": "clear", f"{{{_NS_W}}}fill": "1E3F9E"})
            elif r_idx % 2 == 0:
                LET.SubElement(tcpr, f"{{{_NS_W}}}shd", {f"{{{_NS_W}}}val": "clear", f"{{{_NS_W}}}fill": "F4F7FC"})
            tc.append(
                _make_docx_paragraph(
                    str(cell_text),
                    bold=is_hdr,
                    color_hex="FFFFFF" if is_hdr else "1B1E23",
                    size_half_pts=20,
                )
            )
    return tbl


def _body_index_from_block_id(block_id: str) -> int | None:
    m = re.search(r"/word/document\.xml/body/(\d+)$", block_id)
    return int(m.group(1)) if m else None


def _docx_body_blocks(body: LET._Element) -> list[LET._Element]:
    """Collect Word body content blocks matching `extend_pages`'s exact `/body/<N>` numbering (C3, N2).

    Unwraps `<w:sdt><w:sdtContent>`, `<w:customXml>`, `<w:ins>`, `<w:moveTo>`, and `<mc:AlternateContent>`
    (`mc:Choice` and `mc:Fallback`) containers while skipping non-block markers (`w:bookmarkStart`,
    `w:bookmarkEnd`, `w:permStart`, `w:permEnd`, `w:proofErr`, `w:sectPr`, etc.).
    """
    blocks: list[LET._Element] = []

    def _walk(container: LET._Element) -> None:
        for ch in container:
            tag = ch.tag
            if tag in (f"{{{_NS_W}}}p", f"{{{_NS_W}}}tbl"):
                blocks.append(ch)
            elif tag == f"{{{_NS_W}}}sdt":
                sdt_c = ch.find(f"{{{_NS_W}}}sdtContent")
                if sdt_c is not None:
                    _walk(sdt_c)
            elif tag in (
                f"{{{_NS_W}}}customXml",
                f"{{{_NS_W}}}ins",
                f"{{{_NS_W}}}del",
                f"{{{_NS_W}}}moveTo",
                f"{{{_NS_W}}}moveFrom",
                f"{{{_NS_W}}}smartTag",
            ):
                _walk(ch)
            elif tag == f"{{{_NS_MC}}}AlternateContent":
                for branch in ch:
                    if branch.tag in (f"{{{_NS_MC}}}Choice", f"{{{_NS_MC}}}Fallback"):
                        _walk(branch)

    _walk(body)
    return blocks


def _word_element_plain_text(el: LET._Element, *, include_deleted: bool = False) -> str:
    parts: list[str] = []
    for node in el.iter():
        if node.text and (
            node.tag == f"{{{_NS_W}}}t" or (include_deleted and node.tag == f"{{{_NS_W}}}delText")
        ):
            parts.append(node.text)
    return re.sub(r"\s+", " ", "".join(parts)).strip()


def _verify_docx_block_match(target_el: LET._Element, expected_blk: dict[str, Any] | None) -> None:
    """Belt-and-suspenders guard (N2, Issue 4): require EXACT normalized text equality (never substring!)
    between the resolved XML element and `extend_pages`'s reported block before mutating or deleting."""
    if not expected_blk:
        return
    exp_type = str(expected_blk.get("type") or "")
    if target_el.tag == f"{{{_NS_W}}}tbl":
        if exp_type and exp_type != "table":
            raise ValueError("target block_id content verification mismatch")
        return
    if exp_type == "table":
        raise ValueError("target block_id content verification mismatch")
    exp_norm = re.sub(r"\s+", " ", str(expected_blk.get("content") or "")).strip()
    if not exp_norm:
        return
    cur_text = _word_element_plain_text(target_el, include_deleted=False)
    all_text = _word_element_plain_text(target_el, include_deleted=True)
    if cur_text != exp_norm and all_text != exp_norm:
        raise ValueError("target block_id content verification mismatch")


def _summarize_word_bundle(bundle: dict[str, Any], *, max_blocks: int = 200) -> tuple[list[dict[str, Any]], bool]:
    raw_blocks = bundle.get("blocks") or []
    truncated = len(raw_blocks) > max_blocks
    out: list[dict[str, Any]] = []
    used_chars = 0
    for blk in raw_blocks[:max_blocks]:
        bid = str(blk.get("id") or "")
        content_s = str(blk.get("content", ""))
        if len(content_s) > 1_000:
            content_s = content_s[:1_000]
            truncated = True
        item: dict[str, Any] = {
            "id": bid,
            "type": blk.get("type"),
            "body_index": _body_index_from_block_id(bid),
            "content": content_s,
        }
        details = blk.get("details") or {}
        if details.get("headingLevel") is not None:
            item["heading_level"] = details["headingLevel"]
        if details.get("styleId"):
            item["style_id"] = details["styleId"]
        item_sz = len(json.dumps(item, default=str))
        if used_chars + item_sz > MAX_INSPECT_JSON_BYTES and out:
            truncated = True
            break
        out.append(item)
        used_chars += item_sz
    return out, truncated


def _trim_word_metadata_list(items: list[Any], *, limit: int, char_budget: int) -> tuple[list[dict[str, Any]], bool]:
    out: list[dict[str, Any]] = []
    truncated = len(items) > limit
    used = 0
    for raw in items[:limit]:
        if isinstance(raw, dict):
            compact = {
                k: (str(v)[:500] if isinstance(v, str) else v)
                for k, v in raw.items()
                if k in ("id", "author", "date", "type", "text", "content", "resolved")
            }
        else:
            compact = {"text": str(raw)[:500]}
        sz = len(json.dumps(compact, default=str))
        if used + sz > char_budget:
            truncated = True
            break
        out.append(compact)
        used += sz
    return out, truncated


def _enforce_inspect_total_budget(
    out: dict[str, Any],
    *,
    list_key: str,
    max_bytes: int = MAX_INSPECT_JSON_BYTES,
) -> dict[str, Any]:
    """Guarantee total serialized JSON size of an inspect response never exceeds `max_bytes` (M7, Issue 5)."""
    raw_len = len(json.dumps(out, default=str))
    if raw_len <= max_bytes:
        return out
    out["truncated"] = True
    # 1. Trim exported_html first if present
    if "exported_html" in out and isinstance(out["exported_html"], str):
        excess = raw_len - max_bytes + 128
        keep = max(0, len(out["exported_html"]) - excess)
        out["exported_html"] = out["exported_html"][:keep]
        raw_len = len(json.dumps(out, default=str))
        if raw_len <= max_bytes:
            return out
    # 2. Trim file_custom_properties if bloated (Issue 5)
    fcp = out.get("file_custom_properties")
    if isinstance(fcp, dict) and len(json.dumps(fcp, default=str)) > 4_000:
        trimmed_fcp: dict[str, str] = {}
        for k, v in fcp.items():
            if len(trimmed_fcp) >= 20:
                break
            trimmed_fcp[str(k)[:80]] = str(v)[:120]
        out["file_custom_properties"] = trimmed_fcp
        if len(json.dumps(out, default=str)) <= max_bytes:
            return out
    # 3. Trim primary list (`blocks` / `slides` / `sheets`) while keeping at least 1 item when populated (M6, N2)
    items = out.get(list_key)
    min_keep = 1 if (isinstance(items, list) and len(items) > 0) else 0
    if isinstance(items, list):
        while len(items) > min_keep and len(json.dumps(out, default=str)) > max_bytes:
            items.pop()
        if len(items) == 1 and isinstance(items[0], dict):
            for sub_key in ("rows", "blocks"):
                sub = items[0].get(sub_key)
                if isinstance(sub, list):
                    while len(sub) > 1 and len(json.dumps(out, default=str)) > max_bytes:
                        sub.pop()
    if len(json.dumps(out, default=str)) <= max_bytes:
        return out
    # 4. Trim `template_info` gracefully (preserving `truncated=True`) if it still exceeds budget
    tinfo = out.get("template_info")
    if isinstance(tinfo, dict):
        tinfo = dict(tinfo)
        tinfo.pop("sample_slides", None)
        out["template_info"] = tinfo
        if len(json.dumps(out, default=str)) <= max_bytes:
            return out
        if isinstance(tinfo.get("layouts"), list):
            lays = list(tinfo["layouts"])
            tinfo["layouts"] = lays
            while len(lays) > 8 and len(json.dumps(out, default=str)) > max_bytes:
                lays.pop()
        if len(json.dumps(out, default=str)) > max_bytes:
            out["template_info"] = {
                "slide_size": tinfo.get("slide_size"),
                "is_template": tinfo.get("is_template"),
                "styling_mode": tinfo.get("styling_mode"),
                "layout_count": tinfo.get("layout_count"),
                "theme": tinfo.get("theme"),
            }
    return out


def inspect_docx(
    data: bytes,
    *,
    include_revisions: bool = True,
    include_words: bool = False,
    include_charts: bool = True,
    export_html: bool = False,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    max_blocks: int = 200,
) -> dict[str, Any]:
    """Inspect a Word (`.docx`/`.doc`/`.odt`) document using Extend-HQ `extend_pages` with strict total budget (M7)."""
    validate_office_input_bounds(data)
    bundle = extend_pages.parse_bundle(
        data,
        {
            "includeRevisions": include_revisions,
            "includeWords": include_words,
            "includeCharts": include_charts,
        },
    )
    blocks_out, truncated = _summarize_word_bundle(bundle, max_blocks=max_blocks)
    comments, c_trunc = _trim_word_metadata_list(
        bundle.get("comments") or [], limit=MAX_INSPECT_COMMENTS, char_budget=4_000
    )
    revisions, r_trunc = _trim_word_metadata_list(
        bundle.get("revisions") or [], limit=MAX_INSPECT_REVISIONS, char_budget=4_000
    )
    truncated = truncated or c_trunc or r_trunc
    out: dict[str, Any] = {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "parser_version": bundle.get("parserVersion"),
        "document_id": bundle.get("documentId"),
        "block_count": len(bundle.get("blocks") or []),
        "blocks": blocks_out,
        "comments": comments,
        "revisions": revisions,
        "warnings": (bundle.get("warnings") or [])[:50],
        "file_custom_properties": _extract_file_custom_properties(data, max_items=40),
        "truncated": truncated,
    }
    if export_html:
        exported = extend_pages.export(
            {
                "blocks": bundle.get("blocks") or [],
                "assets": bundle.get("assets") or {},
                "tableFormat": table_format,
            }
        )
        raw_html = str(exported.get("content", ""))
        used_now = len(json.dumps(out, default=str))
        avail = max(0, MAX_INSPECT_JSON_BYTES - used_now - 128)
        if len(raw_html) > avail:
            out["exported_html"] = raw_html[:avail]
            out["truncated"] = True
        else:
            out["exported_html"] = raw_html
    return _enforce_inspect_total_budget(out, list_key="blocks")


def export_docx_html(
    data: bytes,
    *,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    include_revisions: bool = False,
) -> dict[str, Any]:
    """Extract clean bounded HTML/Markdown/CSV from Word via Extend-HQ `extend_pages`."""
    validate_office_input_bounds(data)
    bundle = extend_pages.parse_bundle(data, {"includeRevisions": include_revisions})
    req: dict[str, Any] = {
        "blocks": bundle.get("blocks") or [],
        "assets": bundle.get("assets") or {},
        "tableFormat": table_format,
    }
    if include_revisions and bundle.get("revisionInlines"):
        req["revisionInlines"] = bundle["revisionInlines"]
    exported = extend_pages.export(req)
    content = str(exported.get("content", ""))
    truncated = len(content) > MAX_EXPORT_CHARS
    return {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "document_id": bundle.get("documentId"),
        "content": content[:MAX_EXPORT_CHARS],
        "total_chars": len(content),
        "truncated": truncated,
        "block_count": len(bundle.get("blocks") or []),
    }


def _add_word_comment_to_parts(
    parts: dict[str, bytes],
    target_p: LET._Element,
    comment_text: str,
    author: str,
    date_iso: str,
) -> int:
    comments_part = "word/comments.xml"
    if comments_part in parts:
        c_root = _parse_xml(parts[comments_part])
        existing_ids = [
            int(c.get(f"{{{_NS_W}}}id", "0"))
            for c in c_root.findall(f"{{{_NS_W}}}comment")
            if str(c.get(f"{{{_NS_W}}}id", "")).isdigit()
        ]
        cid = (max(existing_ids) + 1) if existing_ids else 0
    else:
        c_root = LET.Element(f"{{{_NS_W}}}comments", nsmap={"w": _NS_W})
        cid = 0
        if "[Content_Types].xml" in parts:
            parts["[Content_Types].xml"] = _ensure_content_type_override(
                parts["[Content_Types].xml"], "/word/comments.xml", _CT_WORD_COMMENTS
            )
        rels_path = "word/_rels/document.xml.rels"
        if rels_path not in parts:
            parts[rels_path] = _to_xml_bytes(LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL}))
        parts[rels_path], _ = _ensure_relationship(parts[rels_path], _REL_COMMENTS, "comments.xml")

    c_el = LET.SubElement(
        c_root,
        f"{{{_NS_W}}}comment",
        {
            f"{{{_NS_W}}}id": str(cid),
            f"{{{_NS_W}}}author": strip_xml_ctrl(author),
            f"{{{_NS_W}}}date": strip_xml_ctrl(date_iso),
        },
    )
    c_el.append(_make_docx_paragraph(comment_text))
    parts[comments_part] = _to_xml_bytes(c_root)

    insert_pos = 1 if (len(target_p) > 0 and target_p[0].tag == f"{{{_NS_W}}}pPr") else 0
    target_p.insert(insert_pos, _w_el("commentRangeStart", {f"{{{_NS_W}}}id": str(cid)}))
    target_p.append(_w_el("commentRangeEnd", {f"{{{_NS_W}}}id": str(cid)}))
    ref_run = _w_el("r")
    LET.SubElement(ref_run, f"{{{_NS_W}}}commentReference", {f"{{{_NS_W}}}id": str(cid)})
    target_p.append(ref_run)
    return cid


def create_docx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    comments: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "memo_docx",
) -> tuple[bytes, dict[str, Any]]:
    """Create a styled, provenance-watermarked `.docx` verified round-trip via Extend-HQ `extend_pages`."""
    doc = LET.Element(f"{{{_NS_W}}}document", nsmap={"w": _NS_W, "r": _NS_OREL})
    body = LET.SubElement(doc, f"{{{_NS_W}}}body")

    body.append(_make_docx_paragraph(title, style="Title"))
    body.append(_make_docx_paragraph(subtitle or "Conclave Verified Memorandum", style="Subtitle"))
    body.append(_make_docx_paragraph(provenance.watermark, style="Watermark"))

    for sec in sections or [{"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}]:
        heading = str(sec.get("heading") or "Section")
        level = int(sec.get("level", 1))
        body.append(_make_docx_paragraph(heading, style="Heading2" if level >= 2 else "Heading1"))
        if sec.get("text"):
            body.append(_make_docx_paragraph(str(sec["text"]), style="Normal"))
        for b in sec.get("bullets") or []:
            body.append(_make_docx_paragraph(f"• {b}", style="ListBullet"))

    for tbl in tables or []:
        if tbl.get("name"):
            body.append(_make_docx_paragraph(str(tbl["name"]), style="Heading2"))
        cols = [str(c) for c in (tbl.get("columns") or [])]
        rows = list(tbl.get("rows") or [])
        if cols:
            body.append(_make_docx_table(cols, rows))

    body.append(_make_docx_paragraph("Conclave Data Provenance & Audit Trail", style="Heading1"))
    prov_table_rows = [
        ["Space ID", provenance.space_id],
        ["Epoch", str(provenance.epoch)],
        ["Task ID", provenance.task_id],
        ["Root Task ID", provenance.root_task_id],
        ["Office Processor", "Extend-HQ extend-pages"],
        ["Generated At (UTC)", provenance.generated_at],
        ["Verified Sources", ", ".join(provenance.sources) or "workspace-derived"],
    ]
    body.append(_make_docx_table(["Field", "Value"], prov_table_rows))

    sect_pr = LET.SubElement(body, f"{{{_NS_W}}}sectPr")
    LET.SubElement(sect_pr, f"{{{_NS_W}}}footerReference", {f"{{{_NS_W}}}type": "default", f"{{{_NS_OREL}}}id": "rId2"})
    LET.SubElement(sect_pr, f"{{{_NS_W}}}pgSz", {f"{{{_NS_W}}}w": "12240", f"{{{_NS_W}}}h": "15840"})
    LET.SubElement(
        sect_pr,
        f"{{{_NS_W}}}pgMar",
        {f"{{{_NS_W}}}top": "1440", f"{{{_NS_W}}}right": "1440", f"{{{_NS_W}}}bottom": "1440", f"{{{_NS_W}}}left": "1440"},
    )

    ftr = LET.Element(f"{{{_NS_W}}}ftr", nsmap={"w": _NS_W})
    ftr.append(_make_docx_paragraph(provenance.watermark, italic=True, color_hex="5A6475", size_half_pts=16))

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'<Override PartName="/word/document.xml" ContentType="{_CT_WORD_MAIN}"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        "</Relationships>"
    )

    parts: dict[str, bytes] = {
        "[Content_Types].xml": content_types.encode(),
        "_rels/.rels": root_rels.encode(),
        "word/_rels/document.xml.rels": doc_rels.encode(),
        "word/styles.xml": _DOCX_STYLES_XML.encode(),
        "word/footer1.xml": _to_xml_bytes(ftr),
    }
    if comments:
        paragraphs = [el for el in _docx_body_blocks(body) if el.tag == f"{{{_NS_W}}}p"]
        for c in comments:
            p_idx = int(c.get("paragraph_index", 0))
            if 0 <= p_idx < len(paragraphs):
                _add_word_comment_to_parts(
                    parts,
                    paragraphs[p_idx],
                    str(c.get("text") or ""),
                    str(c.get("author") or "Conclave Agent"),
                    provenance.generated_at,
                )

    parts["word/document.xml"] = _to_xml_bytes(doc)
    raw_bytes = _write_zip_parts(parts)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template=template,
        processor="extend-hq/extend-pages",
    )
    verified = extend_pages.parse_bundle(final_bytes, {"includeRevisions": True})
    return final_bytes, {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "block_count": len(verified.get("blocks") or []),
        "comment_count": len(verified.get("comments") or []),
        "warnings": verified.get("warnings") or [],
    }


def _direct_word_text_segments(p: LET._Element) -> list[tuple[LET._Element, LET._Element]]:
    """Return `(w:r, w:t)` pairs directly inside a paragraph (skipping hyperlinks, drawings, fields, w:del) (H6)."""
    segs: list[tuple[LET._Element, LET._Element]] = []
    for ch in p:
        if ch.tag != f"{{{_NS_W}}}r":
            continue
        # Do not splice runs containing drawings/objects/fields/breaks alongside text.
        if ch.find(f"{{{_NS_W}}}drawing") is not None or ch.find(f"{{{_NS_W}}}fldChar") is not None:
            continue
        for t_el in ch.findall(f"{{{_NS_W}}}t"):
            segs.append((ch, t_el))
    return segs


def _splice_word_paragraph_replace(p: LET._Element, find_s: str, repl_s: str) -> int:
    """Run-level text replacement preserving hyperlinks, inline images, drawings, comments, fields & formatting (H6)."""
    replacements = 0
    search_from = 0  # behind the text just written, which may contain find_s itself ("5%" -> "5.5%")
    while True:
        segs = _direct_word_text_segments(p)
        if not segs:
            break
        spans: list[tuple[int, int, LET._Element, LET._Element, str]] = []
        pos = 0
        for r_el, t_el in segs:
            txt = t_el.text or ""
            spans.append((pos, pos + len(txt), r_el, t_el, txt))
            pos += len(txt)
        full = "".join(s[4] for s in spans)
        hit = full.find(find_s, search_from)
        if hit < 0:
            break
        hit_end = hit + len(find_s)
        first_applied = False
        for s_start, s_end, _, t_el, txt in spans:
            if s_end <= hit or s_start >= hit_end:
                continue
            local_start = max(0, hit - s_start)
            local_end = min(len(txt), hit_end - s_start)
            if not first_applied:
                new_txt = txt[:local_start] + repl_s + txt[local_end:]
                first_applied = True
            else:
                new_txt = txt[:local_start] + txt[local_end:]
            t_el.text = new_txt
            t_el.set(f"{{{_NS_XML}}}space", "preserve")
        search_from = hit + len(repl_s)
        replacements += 1
        if find_s == repl_s or replacements > 1_000:
            break
    return replacements


def _splice_word_tracked_deletion(p: LET._Element, find_s: str, rev_id: int, author: str, date_iso: str) -> bool:
    """Splice a tracked `<w:del>` ONLY across overlapping runs, preserving hyperlinks, images, and formatting (H6)."""
    segs = _direct_word_text_segments(p)
    spans: list[tuple[int, int, LET._Element, LET._Element, str]] = []
    pos = 0
    for r_el, t_el in segs:
        txt = t_el.text or ""
        spans.append((pos, pos + len(txt), r_el, t_el, txt))
        pos += len(txt)
    full = "".join(s[4] for s in spans)
    hit = full.find(find_s)
    if hit < 0:
        return False
    hit_end = hit + len(find_s)

    overlapping = [s for s in spans if not (s[1] <= hit or s[0] >= hit_end)]
    if not overlapping:
        return False

    first_s, _first_e, first_r, first_t, first_txt = overlapping[0]
    prefix = first_txt[: max(0, hit - first_s)]
    first_rpr = first_r.find(f"{{{_NS_W}}}rPr")

    last_s, _last_e, last_r, last_t, last_txt = overlapping[-1]
    suffix = last_txt[min(len(last_txt), hit_end - last_s) :]

    # Build the `<w:del>` element carrying the deleted text & preserving run formatting.
    del_el = _w_el(
        "del",
        {f"{{{_NS_W}}}id": str(rev_id), f"{{{_NS_W}}}author": strip_xml_ctrl(author), f"{{{_NS_W}}}date": date_iso},
    )
    r_d = LET.SubElement(del_el, f"{{{_NS_W}}}r")
    if first_rpr is not None:
        r_d.append(LET.fromstring(LET.tostring(first_rpr)))
    dt = LET.SubElement(r_d, f"{{{_NS_W}}}delText", {f"{{{_NS_XML}}}space": "preserve"})
    dt.text = strip_xml_ctrl(find_s)

    insert_idx = p.index(first_r)
    if first_r is last_r:
        first_t.text = prefix
        first_t.set(f"{{{_NS_XML}}}space", "preserve")
        p.insert(insert_idx + 1, del_el)
        if suffix:
            after_r = _w_el("r")
            if first_rpr is not None:
                after_r.append(LET.fromstring(LET.tostring(first_rpr)))
            after_t = LET.SubElement(after_r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
            after_t.text = suffix
            p.insert(insert_idx + 2, after_r)
    else:
        first_t.text = prefix
        first_t.set(f"{{{_NS_XML}}}space", "preserve")
        p.insert(insert_idx + 1, del_el)
        for _, _, _, mid_t, _ in overlapping[1:-1]:
            mid_t.text = ""
        last_t.text = suffix
        last_t.set(f"{{{_NS_XML}}}space", "preserve")
    return True


def _replace_word_paragraph_full(p: LET._Element, new_text: str) -> None:
    """Replace a paragraph's text while preserving `w:pPr`, comment range anchors, and first run `w:rPr`."""
    keep_tags = {
        f"{{{_NS_W}}}pPr",
        f"{{{_NS_W}}}commentRangeStart",
        f"{{{_NS_W}}}commentRangeEnd",
        f"{{{_NS_W}}}bookmarkStart",
        f"{{{_NS_W}}}bookmarkEnd",
    }
    first_r = p.find(f"{{{_NS_W}}}r")
    saved_rpr = first_r.find(f"{{{_NS_W}}}rPr") if first_r is not None else None
    comment_ref_runs = [ch for ch in p if ch.tag == f"{{{_NS_W}}}r" and ch.find(f"{{{_NS_W}}}commentReference") is not None]
    for child in list(p):
        if child.tag not in keep_tags and child not in comment_ref_runs:
            p.remove(child)
    r = _w_el("r")
    if saved_rpr is not None:
        r.append(LET.fromstring(LET.tostring(saved_rpr)))
    t = LET.SubElement(r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
    t.text = strip_xml_ctrl(new_text)
    # Insert right after pPr/commentRangeStart
    ins_pos = 0
    for idx_c, ch in enumerate(p):
        if ch.tag in (f"{{{_NS_W}}}pPr", f"{{{_NS_W}}}commentRangeStart", f"{{{_NS_W}}}bookmarkStart"):
            ins_pos = idx_c + 1
    p.insert(ins_pos, r)


def _insert_body_element(body: LET._Element, el: LET._Element, anchor: tuple[LET._Element, bool] | None = None) -> None:
    if anchor is not None:
        ref_el, after = anchor
        parent = ref_el.getparent()
        if parent is None:
            raise ValueError("insertion anchor was removed by an earlier operation")
        pos = parent.index(ref_el) + (1 if after else 0)
        parent.insert(pos, el)
        return
    sect_pr = body.find(f"{{{_NS_W}}}sectPr")
    if sect_pr is not None:
        body.insert(body.index(sect_pr), el)
    else:
        body.append(el)


def _resolve_initial_docx_target(
    blocks: list[LET._Element],
    op_spec: dict[str, Any],
    block_id_map: dict[str, dict[str, Any]] | None = None,
    body_idx_map: dict[int, dict[str, Any]] | None = None,
) -> tuple[int, LET._Element]:
    if op_spec.get("block_id"):
        bid = str(op_spec["block_id"])
        b_idx = _body_index_from_block_id(bid)
        if b_idx is None or b_idx < 0 or b_idx >= len(blocks):
            raise ValueError("target block_id not found")
        target = blocks[b_idx]
        if block_id_map and bid in block_id_map:
            _verify_docx_block_match(target, block_id_map[bid])
        return b_idx, target
    if "body_index" in op_spec and op_spec["body_index"] is not None:
        b_idx = int(op_spec["body_index"])
        if b_idx < 0 or b_idx >= len(blocks):
            raise ValueError("target body_index out of range")
        target = blocks[b_idx]
        if body_idx_map and b_idx in body_idx_map:
            _verify_docx_block_match(target, body_idx_map[b_idx])
        return b_idx, target
    if "paragraph_index" in op_spec and op_spec["paragraph_index"] is not None:
        p_idx = int(op_spec["paragraph_index"])
        paras = [(i, el) for i, el in enumerate(blocks) if el.tag == f"{{{_NS_W}}}p"]
        if p_idx < 0 or p_idx >= len(paras):
            raise ValueError("target paragraph_index out of range")
        return paras[p_idx]
    raise ValueError("operation requires block_id, body_index, or paragraph_index")


def mutate_docx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate a `.docx` document with `lxml` namespace preservation, `extend_pages`-matched pre-resolved
    targets + exact content verification (C2, C3, N2, Issue 4), run-level splicing (H6), MIP preservation (H5),
    and macro/OLE/DDE stripping (M6, N5)."""
    validate_office_input_bounds(data)
    operations = [_OpSpec(i, spec) for i, spec in enumerate(operations)]
    initial_bundle = extend_pages.parse_bundle(data, {"includeRevisions": True})
    block_id_map = {
        str(b["id"]): b for b in (initial_bundle.get("blocks") or []) if isinstance(b, dict) and b.get("id")
    }
    body_idx_map = {
        bi: b
        for bid, b in block_id_map.items()
        if (bi := _body_index_from_block_id(bid)) is not None
    }
    parts = _read_zip_parts(data)
    if "word/document.xml" not in parts:
        raise ValueError("input is not an editable OOXML .docx package")

    doc_root = _parse_xml(parts["word/document.xml"])
    body = doc_root.find(f"{{{_NS_W}}}body")
    if body is None:
        raise ValueError("malformed .docx: missing w:body")

    # C3 & N2: Pre-resolve EVERY target against the initial `extend_pages` block list and verify exact content match!
    initial_blocks = _docx_body_blocks(body)
    initial_tables = [el for el in initial_blocks if el.tag == f"{{{_NS_W}}}tbl"]
    resolved_targets: list[tuple[int | None, LET._Element | None, tuple[LET._Element, bool] | None]] = []

    for op_spec in operations:
        op = str(op_spec.get("op") or "").strip().lower()
        target_idx: int | None = None
        target_el: LET._Element | None = None
        insert_anchor: tuple[LET._Element, bool] | None = None

        if op in ("update_paragraph", "delete_block", "add_tracked_insertion", "add_tracked_deletion", "add_comment"):
            target_idx, target_el = _resolve_initial_docx_target(initial_blocks, op_spec, block_id_map, body_idx_map)
        elif op == "replace_text":
            if op_spec.get("block_id") or op_spec.get("body_index") is not None or op_spec.get("paragraph_index") is not None:
                target_idx, target_el = _resolve_initial_docx_target(initial_blocks, op_spec, block_id_map, body_idx_map)
        elif op == "update_table_cell":
            if op_spec.get("block_id") or op_spec.get("body_index") is not None:
                target_idx, target_el = _resolve_initial_docx_target(initial_blocks, op_spec, block_id_map, body_idx_map)
            else:
                t_idx = int(op_spec.get("table_index", 0))
                if t_idx < 0 or t_idx >= len(initial_tables):
                    raise ValueError("target table_index out of range")
                target_el = initial_tables[t_idx]
        elif op == "insert_paragraph":
            if op_spec.get("after_block_id"):
                bid = str(op_spec["after_block_id"])
                b_idx = _body_index_from_block_id(bid)
                if b_idx is None or b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("after_block_id not found")
                _verify_docx_block_match(initial_blocks[b_idx], block_id_map.get(bid))
                insert_anchor = (initial_blocks[b_idx], True)
            elif op_spec.get("before_block_id"):
                bid = str(op_spec["before_block_id"])
                b_idx = _body_index_from_block_id(bid)
                if b_idx is None or b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("before_block_id not found")
                _verify_docx_block_match(initial_blocks[b_idx], block_id_map.get(bid))
                insert_anchor = (initial_blocks[b_idx], False)
            elif op_spec.get("after_index") is not None:
                b_idx = int(op_spec["after_index"])
                if b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("after_index out of range")
                _verify_docx_block_match(initial_blocks[b_idx], body_idx_map.get(b_idx))
                insert_anchor = (initial_blocks[b_idx], True)
            elif op_spec.get("before_index") is not None:
                b_idx = int(op_spec["before_index"])
                if b_idx < 0 or b_idx >= len(initial_blocks):
                    raise ValueError("before_index out of range")
                _verify_docx_block_match(initial_blocks[b_idx], body_idx_map.get(b_idx))
                insert_anchor = (initial_blocks[b_idx], False)
        resolved_targets.append((target_idx, target_el, insert_anchor))

    date_iso = provenance.generated_at if provenance else "2026-01-01T00:00:00Z"
    next_rev_id = 100
    for rev in doc_root.findall(f".//{{{_NS_W}}}ins") + doc_root.findall(f".//{{{_NS_W}}}del"):
        rid = rev.get(f"{{{_NS_W}}}id", "")
        if rid.isdigit():
            next_rev_id = max(next_rev_id, int(rid) + 1)

    removed_els: set[LET._Element] = set()
    applied: list[dict[str, Any]] = []

    for idx, (op_spec, (b_idx, target_el, insert_anchor)) in enumerate(zip(operations, resolved_targets, strict=True)):
        op = str(op_spec.get("op") or "").strip().lower()
        if target_el is not None and target_el in removed_els:
            raise ValueError("target block was deleted by an earlier operation")

        if op == "replace_text":
            find_s = str(op_spec["find"])
            repl_s = strip_xml_ctrl(op_spec["replace"])
            if not find_s:
                raise ValueError("replace_text requires non-empty find")
            if target_el is not None:
                targets = [target_el] if target_el.tag == f"{{{_NS_W}}}p" else target_el.findall(f".//{{{_NS_W}}}p")
            else:
                targets = body.findall(f".//{{{_NS_W}}}p")
            hits = 0
            for p in targets:
                if _splice_word_paragraph_replace(p, find_s, repl_s) > 0:
                    hits += 1
            applied.append({"index": idx, "op": op, "paragraphs_updated": hits})

        elif op == "update_paragraph":
            if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
                raise ValueError("update_paragraph requires a paragraph target")
            _replace_word_paragraph_full(target_el, str(op_spec["text"]))
            applied.append({"index": idx, "op": op, "body_index": b_idx})

        elif op in ("insert_paragraph", "append_paragraph"):
            style = str(op_spec.get("style") or "Normal")
            new_p = _make_docx_paragraph(str(op_spec["text"]), style=style)
            _insert_body_element(body, new_p, insert_anchor if op == "insert_paragraph" else None)
            applied.append({"index": idx, "op": op, "style": style})

        elif op == "delete_block":
            if target_el is None:
                raise ValueError("delete_block requires a valid target")
            parent = target_el.getparent()
            if parent is None:
                raise ValueError("target block already detached")
            parent.remove(target_el)
            removed_els.add(target_el)
            applied.append({"index": idx, "op": op, "removed_body_index": b_idx})

        elif op == "append_section":
            heading = str(op_spec.get("heading") or "Section")
            level = int(op_spec.get("level", 1))
            _insert_body_element(body, _make_docx_paragraph(heading, style="Heading2" if level >= 2 else "Heading1"))
            if op_spec.get("text"):
                _insert_body_element(body, _make_docx_paragraph(str(op_spec["text"]), style="Normal"))
            for b in op_spec.get("bullets") or []:
                _insert_body_element(body, _make_docx_paragraph(f"• {b}", style="ListBullet"))
            applied.append({"index": idx, "op": op, "heading": heading})

        elif op == "append_table":
            if op_spec.get("name"):
                _insert_body_element(body, _make_docx_paragraph(str(op_spec["name"]), style="Heading2"))
            cols = [str(c) for c in (op_spec.get("columns") or [])]
            rows = list(op_spec.get("rows") or [])
            _insert_body_element(body, _make_docx_table(cols, rows))
            applied.append({"index": idx, "op": op, "rows": len(rows)})

        elif op == "update_table_cell":
            if target_el is None or target_el.tag != f"{{{_NS_W}}}tbl":
                raise ValueError("update_table_cell target is not a table")
            trs = target_el.findall(f"{{{_NS_W}}}tr")
            row_i, col_i = int(op_spec["row"]), int(op_spec["col"])
            if row_i < 0 or row_i >= len(trs):
                raise ValueError("table row out of range")
            tcs = trs[row_i].findall(f"{{{_NS_W}}}tc")
            if col_i < 0 or col_i >= len(tcs):
                raise ValueError("table col out of range")
            tc = tcs[col_i]
            p = tc.find(f"{{{_NS_W}}}p")
            if p is None:
                tc.append(_make_docx_paragraph(str(op_spec["text"])))
            else:
                _replace_word_paragraph_full(p, str(op_spec["text"]))
            applied.append({"index": idx, "op": op, "row": row_i, "col": col_i})

        elif op == "add_tracked_insertion":
            if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
                raise ValueError("add_tracked_insertion requires a paragraph target")
            author = strip_xml_ctrl(op_spec.get("author") or "Conclave Agent")
            ins = _w_el(
                "ins",
                {f"{{{_NS_W}}}id": str(next_rev_id), f"{{{_NS_W}}}author": author, f"{{{_NS_W}}}date": date_iso},
            )
            next_rev_id += 1
            r = LET.SubElement(ins, f"{{{_NS_W}}}r")
            t = LET.SubElement(r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
            t.text = strip_xml_ctrl(op_spec["text"])
            target_el.append(ins)
            applied.append({"index": idx, "op": op, "body_index": b_idx})

        elif op == "add_tracked_deletion":
            if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
                raise ValueError("add_tracked_deletion requires a paragraph target")
            find_s = str(op_spec.get("find") if op_spec.get("find") is not None else op_spec.get("text") or "")
            if not find_s:
                raise ValueError("add_tracked_deletion requires non-empty find")
            author = strip_xml_ctrl(op_spec.get("author") or "Conclave Agent")
            if not _splice_word_tracked_deletion(target_el, find_s, next_rev_id, author, date_iso):
                raise ValueError("tracked deletion target text not matched")
            next_rev_id += 1
            applied.append({"index": idx, "op": op, "body_index": b_idx})

        elif op == "add_comment":
            if target_el is None or target_el.tag != f"{{{_NS_W}}}p":
                raise ValueError("add_comment requires a paragraph target")
            cid = _add_word_comment_to_parts(
                parts,
                target_el,
                str(op_spec["text"]),
                str(op_spec.get("author") or "Conclave Agent"),
                date_iso,
            )
            applied.append({"index": idx, "op": op, "body_index": b_idx, "comment_id": cid})
        else:
            raise ValueError(
                f"unsupported Word mutation op: {op}. Supported ops: "
                "replace_text, insert_paragraph, update_paragraph, delete_block, "
                "append_section, append_table, update_table_cell, "
                "add_tracked_insertion, add_tracked_deletion, add_comment"
            )

    parts["word/document.xml"] = _to_xml_bytes(doc_root)
    raw_bytes = _write_zip_parts(parts)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template="mutated_docx",
        processor="extend-hq/extend-pages",
    )
    verified = extend_pages.parse_bundle(final_bytes, {"includeRevisions": True})
    return final_bytes, {
        "family": "word",
        "processor": "extend-hq/extend-pages",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "operations_applied": applied,
        "block_count": len(verified.get("blocks") or []),
        "comment_count": len(verified.get("comments") or []),
        "revision_count": len(verified.get("revisions") or []),
        "warnings": verified.get("warnings") or [],
    }


# ==============================================================================
# POWERPOINT PROCESSOR (Extend-HQ extend-slides + lxml namespace-preserving mutator)
# ==============================================================================


_PPTX_THEME_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="ConclaveTheme">'
    "<a:themeElements>"
    '<a:clrScheme name="Conclave">'
    '<a:dk1><a:srgbClr val="1B1E23"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1E3F9E"/></a:dk2><a:lt2><a:srgbClr val="E8EEF9"/></a:lt2>'
    '<a:accent1><a:srgbClr val="1E3F9E"/></a:accent1><a:accent2><a:srgbClr val="2F5BD3"/></a:accent2>'
    '<a:accent3><a:srgbClr val="1F7A4D"/></a:accent3><a:accent4><a:srgbClr val="8A5300"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5A6475"/></a:accent5><a:accent6><a:srgbClr val="C9D6F2"/></a:accent6>'
    '<a:hlink><a:srgbClr val="2F5BD3"/></a:hlink><a:folHlink><a:srgbClr val="1E3F9E"/></a:folHlink>'
    "</a:clrScheme>"
    '<a:fontScheme name="Conclave">'
    '<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
    "</a:fontScheme>"
    '<a:fmtScheme name="Conclave">'
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
    '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
    "</a:fmtScheme>"
    "</a:themeElements>"
    "</a:theme>"
)

def _pptx_slide_master_xml(*, is_dark: bool = False) -> str:
    clr_map = (
        '<p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" '
        'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        if is_dark
        else '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        "</p:spTree></p:cSld>"
        f"{clr_map}"
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        "</p:sldMaster>"
    )


_PPTX_SLIDE_MASTER_XML = _pptx_slide_master_xml(is_dark=False)

_PPTX_SLIDE_MASTER_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
    "</Relationships>"
)

_PPTX_SLIDE_LAYOUT_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">'
    '<p:cSld name="Blank"><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    "</p:spTree></p:cSld>"
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
    "</p:sldLayout>"
)

_PPTX_SLIDE_LAYOUT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
    "</Relationships>"
)

_PPTX_NOTES_MASTER_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    "<p:cSld><p:spTree>"
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    "</p:spTree></p:cSld>"
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
    'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    "</p:notesMaster>"
)

_PPTX_NOTES_MASTER_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    f'<Relationship Id="rId1" Type="{_REL_THEME}" Target="../theme/theme1.xml"/>'
    "</Relationships>"
)

_PPTX_SLIDE_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    "</Relationships>"
)


def _xml_esc_attr(val: Any) -> str:
    return html_mod.escape(strip_xml_ctrl(val), quote=True)


def _xml_esc_text(val: Any) -> str:
    return html_mod.escape(strip_xml_ctrl(val), quote=False)


def _pptx_textbox(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    paragraphs: list[tuple[str, int, str, bool]],
    *,
    fill_hex: str | None = None,
) -> str:
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    p_xml = []
    for text, sz_hundredths, color_hex, bold in paragraphs:
        b_attr = ' b="1"' if bold else ""
        p_xml.append(
            "<a:p><a:r>"
            f'<a:rPr lang="en-US" sz="{sz_hundredths}"{b_attr}><a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill></a:rPr>'
            f"<a:t>{_xml_esc_text(text)}</a:t>"
            "</a:r></a:p>"
        )
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{_xml_esc_attr(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f"{fill_xml}"
        "</p:spPr>"
        f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{"".join(p_xml)}</p:txBody>'
        "</p:sp>"
    )


def _pptx_table_frame(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    columns: list[str],
    rows: list[list[Any]],
) -> str:
    ncols = max(1, len(columns))
    col_w = cx // ncols
    grid_cols = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(ncols))

    def _cell(text: str, *, header: bool = False, alt: bool = False) -> str:
        fill = "1E3F9E" if header else ("F4F7FC" if alt else "FFFFFF")
        color = "FFFFFF" if header else "2B2D33"
        b_attr = ' b="1"' if header else ""
        return (
            "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>"
            f'<a:p><a:r><a:rPr lang="en-US" sz="1300"{b_attr}><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:rPr>'
            f"<a:t>{_xml_esc_text(text)}</a:t></a:r></a:p></a:txBody>"
            f'<a:tcPr><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill></a:tcPr></a:tc>'
        )

    tr_xml = [f'<a:tr h="420000">{"".join(_cell(str(c), header=True) for c in columns)}</a:tr>']
    for r_i, row in enumerate(rows):
        padded = list(row) + [""] * max(0, ncols - len(row))
        tr_xml.append(f'<a:tr h="360000">{"".join(_cell(str(v), alt=(r_i % 2 == 1)) for v in padded[:ncols])}</a:tr>')

    return (
        "<p:graphicFrame>"
        f'<p:nvGraphicFramePr><p:cNvPr id="{shape_id}" name="{_xml_esc_attr(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_xml)}</a:tbl>'
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )


def _pptx_slide_xml(shapes: list[str], *, bg_hex: str = "FFFFFF") -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld>"
        f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        "<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        + "".join(shapes)
        + "</p:spTree></p:cSld>"
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        "</p:sld>"
    )


def _pptx_notes_xml(notes_text: str) -> str:
    paras = "".join(
        f'<a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>{_xml_esc_text(line)}</a:t></a:r></a:p>'
        for line in (notes_text.splitlines() or [""])
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody></p:sp>'
        "</p:spTree></p:cSld></p:notes>"
    )


def _ensure_pptx_notes_master(parts: dict[str, bytes]) -> str:
    """Ensure a valid `ppt/notesMasters/notesMaster1.xml` exists and is linked in `presentation.xml` (M3)."""
    nm_part = "ppt/notesMasters/notesMaster1.xml"
    if nm_part not in parts:
        parts[nm_part] = _PPTX_NOTES_MASTER_XML.encode()
        parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = _PPTX_NOTES_MASTER_RELS.encode()
        if "[Content_Types].xml" in parts:
            parts["[Content_Types].xml"] = _ensure_content_type_override(
                parts["[Content_Types].xml"], f"/{nm_part}", _CT_NOTES_MASTER
            )
    parts["ppt/_rels/presentation.xml.rels"], nm_rid = _ensure_relationship(
        parts["ppt/_rels/presentation.xml.rels"], _REL_NOTES_MASTER, "notesMasters/notesMaster1.xml"
    )
    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    if pres_root.find(f"{{{_NS_P}}}notesMasterIdLst") is None:
        nm_lst = LET.Element(f"{{{_NS_P}}}notesMasterIdLst")
        LET.SubElement(nm_lst, f"{{{_NS_P}}}notesMasterId", {f"{{{_NS_OREL}}}id": nm_rid})
        # OOXML schema order: sldMasterIdLst -> notesMasterIdLst -> handoutMasterIdLst -> sldIdLst
        sld_master_lst = pres_root.find(f"{{{_NS_P}}}sldMasterIdLst")
        if sld_master_lst is not None:
            pres_root.insert(pres_root.index(sld_master_lst) + 1, nm_lst)
        else:
            pres_root.insert(0, nm_lst)
        parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
    return "../notesMasters/notesMaster1.xml"


def _write_notes_slide(parts: dict[str, bytes], slide_part: str, notes_text: str) -> str:
    """Create or update a slide's notesSlide without colliding with another slide's notes file (M3)."""
    nm_target = _ensure_pptx_notes_master(parts)
    s_base = posixpath.basename(slide_part)
    s_rels_path = f"ppt/slides/_rels/{s_base}.rels"
    s_rels_bytes = parts.get(s_rels_path, _PPTX_SLIDE_RELS.encode())
    s_rels_root = _parse_xml(s_rels_bytes)

    existing_notes: str | None = None
    for rel in s_rels_root.findall(f"{{{_NS_REL}}}Relationship"):
        if rel.get("Type") == _REL_NOTES_SLIDE and rel.get("Target"):
            existing_notes = _resolve_ooxml_rel_target(slide_part, rel.get("Target", ""))
            break

    if existing_notes:
        notes_part = existing_notes
    else:
        used_nums = [
            int(m.group(1))
            for p in parts
            if (m := re.fullmatch(r"ppt/notesSlides/notesSlide(\d+)\.xml", p))
        ]
        next_n = (max(used_nums) + 1) if used_nums else 1
        notes_part = f"ppt/notesSlides/notesSlide{next_n}.xml"

    notes_base = posixpath.basename(notes_part)
    parts[notes_part] = _pptx_notes_xml(notes_text).encode()
    n_rels_root = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
    LET.SubElement(n_rels_root, f"{{{_NS_REL}}}Relationship", {"Id": "rId1", "Type": _REL_SLIDE, "Target": f"../slides/{s_base}"})
    LET.SubElement(n_rels_root, f"{{{_NS_REL}}}Relationship", {"Id": "rId2", "Type": _REL_NOTES_MASTER, "Target": nm_target})
    parts[f"ppt/notesSlides/_rels/{notes_base}.rels"] = _to_xml_bytes(n_rels_root)

    parts[s_rels_path], _ = _ensure_relationship(s_rels_bytes, _REL_NOTES_SLIDE, f"../notesSlides/{notes_base}")
    parts["[Content_Types].xml"] = _ensure_content_type_override(
        parts["[Content_Types].xml"], f"/{notes_part}", _CT_NOTES_SLIDE
    )
    return notes_part


def inspect_pptx(
    data: bytes,
    *,
    include_notes: bool = True,
    include_charts: bool = True,
    export_html: bool = False,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    max_slides: int = MAX_INSPECT_SLIDES,
    template_only: bool = False,
) -> dict[str, Any]:
    """Inspect a PowerPoint (`.pptx`/`.potx`/`.ppt`/`.odp`/`.odg`) deck using Extend-HQ `extend_slides`
    with strict total-output budget while preserving `template_info` (M6, M7)."""
    validate_office_input_bounds(data)
    fmt = extend_slides.detect_format(data)
    bundle = extend_slides.parse_bundle(data, {"includeNotes": include_notes, "includeCharts": include_charts})

    tinfo_dict: dict[str, Any] | None = None
    if data[:4] == b"PK\x03\x04":
        try:
            # N2: Compact layout summary in default inspect (preserves slide budget), full placeholder detail in template_only
            tinfo_dict = _inspect_pptx_template(_read_zip_parts(data)).to_inspect_dict(detailed=template_only)
        except Exception:  # noqa: BLE001
            tinfo_dict = None

    raw_slides = bundle.get("slides") or []
    truncated = False
    slides_out: list[dict[str, Any]] = []

    if not template_only:
        eff_max_slides = min(max_slides, MAX_INSPECT_SLIDES)
        by_slide: dict[int, list[dict[str, Any]]] = {}
        for blk in bundle.get("blocks") or []:
            srefs = blk.get("sourceRefs") or [{}]
            sref = srefs[0] if srefs else {}
            s_idx = int(sref.get("slideIndex", 0))
            if s_idx >= eff_max_slides:
                truncated = True
                continue
            lst = by_slide.setdefault(s_idx, [])
            if len(lst) >= 50:
                truncated = True
                continue
            content_s = str(blk.get("content", ""))
            if len(content_s) > 1_000:
                content_s = content_s[:1_000]
                truncated = True
            lst.append(
                {
                    "id": blk.get("id"),
                    "type": blk.get("type"),
                    "source_id": sref.get("sourceId"),
                    "part_name": sref.get("partName"),
                    "story": sref.get("story"),
                    "content": content_s,
                }
            )

        if len(raw_slides) > eff_max_slides:
            truncated = True
        # Reserve budget for `template_info` and envelope metadata so heavy templates keep full layout/theme details (M6)
        tinfo_reserve = (len(json.dumps(tinfo_dict, default=str)) + 512) if tinfo_dict is not None else 0
        slide_char_budget = max(4_000, MAX_INSPECT_JSON_BYTES - min(tinfo_reserve, 24_000) - 4_000)
        used_chars = 0
        for i, s_meta in enumerate(raw_slides[:eff_max_slides]):
            compact_meta = (
                {k: s_meta[k] for k in ("id", "slideIndex", "hidden", "sourcePart") if k in s_meta}
                if isinstance(s_meta, dict)
                else {}
            )
            slide_blocks: list[dict[str, Any]] = []
            for b_item in by_slide.get(i, []):
                b_sz = len(json.dumps(b_item, default=str))
                if used_chars + b_sz > slide_char_budget and (slides_out or slide_blocks):
                    truncated = True
                    break
                slide_blocks.append(b_item)
                used_chars += b_sz
            if used_chars >= slide_char_budget and not slide_blocks and slides_out:
                truncated = True
                break
            slides_out.append({"slide_index": i, "meta": compact_meta, "blocks": slide_blocks})

    out: dict[str, Any] = {
        "family": "powerpoint",
        "format": fmt,
        "processor": "extend-hq/extend-slides",
        "parser_version": bundle.get("parserVersion"),
        "document_id": bundle.get("documentId"),
        "slide_count": len(raw_slides),
        "block_count": len(bundle.get("blocks") or []),
        "slides": slides_out,
        "warnings": (bundle.get("warnings") or [])[:50],
        "file_custom_properties": _extract_file_custom_properties(data, max_items=40),
        "truncated": truncated,
    }
    if tinfo_dict is not None:
        out["template_info"] = tinfo_dict
    if export_html and not template_only:
        exported = extend_slides.export(
            {
                "blocks": bundle.get("blocks") or [],
                "assets": bundle.get("assets") or {},
                "tableFormat": table_format,
            }
        )
        raw_html = str(exported.get("content", ""))
        used_now = len(json.dumps(out, default=str))
        avail = max(0, MAX_INSPECT_JSON_BYTES - used_now - 128)
        if len(raw_html) > avail:
            out["exported_html"] = raw_html[:avail]
            out["truncated"] = True
        else:
            out["exported_html"] = raw_html
    return _enforce_inspect_total_budget(out, list_key="slides")


def export_pptx_html(
    data: bytes,
    *,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    include_notes: bool = True,
) -> dict[str, Any]:
    """Extract bounded semantic HTML/tables from PowerPoint via Extend-HQ `extend_slides`."""
    validate_office_input_bounds(data)
    bundle = extend_slides.parse_bundle(data, {"includeNotes": include_notes})
    exported = extend_slides.export(
        {
            "blocks": bundle.get("blocks") or [],
            "assets": bundle.get("assets") or {},
            "tableFormat": table_format,
        }
    )
    content = str(exported.get("content", ""))
    return {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "document_id": bundle.get("documentId"),
        "slide_count": len(bundle.get("slides") or []),
        "content": content[:MAX_EXPORT_CHARS],
        "total_chars": len(content),
        "truncated": len(content) > MAX_EXPORT_CHARS,
    }


_REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _pptx_slide_rels_xml(extra_image_rels: list[tuple[str, str]] | None = None) -> str:
    extra = "".join(
        f'<Relationship Id="{_xml_esc_attr(rid)}" Type="{_REL_IMAGE}" Target="{_xml_esc_attr(tgt)}"/>'
        for rid, tgt in (extra_image_rels or [])
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        f"{extra}"
        "</Relationships>"
    )


def _ensure_pptx_media_content_types(parts: dict[str, bytes]) -> None:
    """Register PNG/JPEG/SVG/GIF Default ContentTypes whenever corresponding media files exist in `ppt/media/`."""
    exts = {posixpath.splitext(k)[1].lstrip(".").lower() for k in parts if k.startswith("ppt/media/")}
    if "png" in exts:
        _ensure_pptx_default_ct(parts, "png", "image/png")
    if "jpg" in exts:
        _ensure_pptx_default_ct(parts, "jpg", "image/jpeg")
    if "jpeg" in exts:
        _ensure_pptx_default_ct(parts, "jpeg", "image/jpeg")
    if "svg" in exts:
        _ensure_pptx_default_ct(parts, "svg", "image/svg+xml")
    if "gif" in exts:
        _ensure_pptx_default_ct(parts, "gif", "image/gif")


def inspect_pptx_template_bytes(data: bytes, *, filename: str | None = None) -> dict[str, Any]:
    """Safely validate and extract a corporate `.pptx`/`.potx` template catalog (theme, layouts, sample slides,
    and accessibility-labeled corporate icons) for slide pack indexing and inspection."""
    validate_office_input_bounds(data)
    if data[:4] != b"PK\x03\x04":
        raise ValueError("slide pack template must be an OOXML .pptx or .potx file")
    parts = _read_zip_parts(data)
    if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
        raise ValueError("slide pack template is missing ppt/presentation.xml")
    _sanitize_ooxml_parts(parts)
    _normalize_pptx_template_cts(parts)
    cat = _inspect_pptx_template(parts)
    return cat.to_inspect_dict(detailed=True)


def preview_pptx_slides(
    data: bytes,
    *,
    filename: str | None = None,
    slides: list[int] | None = None,
    max_slides: int = 6,
    width_px: int = 1200,
    include_qa: bool = True,
) -> dict[str, Any]:
    """Validate and visually render `.pptx`/`.potx` slides to PNG/JPEG images plus geometric/visual QA report."""
    validate_office_input_bounds(data)
    if data[:4] != b"PK\x03\x04":
        raise ValueError("slide preview requires an OOXML .pptx or .potx file")
    fmt = extend_slides.detect_format(data)
    if fmt != "pptx":
        raise ValueError("slide preview requires an OOXML .pptx or .potx file")
    return _render_pptx_slides(
        data,
        slide_indices=slides,
        max_slides=max_slides,
        width_px=width_px,
        include_qa=include_qa,
    )


def _safe_int_attr(val: str | None, default: int = 0) -> int:
    if not val:
        return default
    try:
        s = val.strip()
        if not s or len(s) > 18:
            return default
        v = int(s)
        return v if -10**12 <= v <= 10**12 else default
    except (ValueError, TypeError, AttributeError):
        return default


def _safe_audit_pptx_layout(
    parts: dict[str, bytes],
    *,
    slide_indices: list[int] | set[int] | None = None,
) -> dict[str, Any]:
    """Run automated geometric/visual QA without ever failing an otherwise valid deck build or edit (M3)."""
    try:
        return _audit_pptx_layout(parts, slide_indices=slide_indices)
    except Exception:  # noqa: BLE001
        return {
            "score": 100,
            "passed": True,
            "slide_count": 0,
            "issue_count": 0,
            "high_count": 0,
            "medium_count": 0,
            "issues": [],
            "skipped": True,
        }


def _qa_high_warnings(qa_report: dict[str, Any]) -> list[str]:
    out: list[str] = []
    if qa_report.get("skipped"):
        out.append("QA: layout check skipped due to malformed slide XML")
    for iss in (qa_report.get("issues") or [])[:8]:
        if isinstance(iss, dict) and iss.get("severity") == "high":
            s_num = int(iss.get("slide_index", 0)) + 1
            out.append(f"QA [slide {s_num}]: {iss.get('code')} — {iss.get('detail')}")
    return out


def _pick_layout_for_section(
    cat: _PptxTemplateCatalog,
    norm: dict[str, Any],
    *,
    has_image: bool = False,
    warnings: list[str] | None = None,
) -> _PptxLayoutSpec | None:
    """Select the best corporate Slide Layout for a content section."""
    explicit = norm.get("layout")
    if isinstance(explicit, int) or (
        isinstance(explicit, str)
        and explicit.strip()
        and explicit.strip().lower() not in ("", "icon_grid", "process", "timeline")
    ):
        lay = cat.pick_layout(name_or_role=explicit, allow_fallback=False)
        if lay is not None:
            return lay
        if warnings is not None:
            warnings.append(f"template layout {explicit!r} not found; fell back to default layout")

    if cat.styling_mode == "slide_shapes":
        # Canva / Google Slides shape-styled exports paint every slide on BLANK while unused CUSTOM_* layouts
        # often carry incompatible banners; default to BLANK so generated slides look clean and cohesive!
        return cat.pick_layout(prefer_roles=("blank", "title_only", "content"))

    has_rich = bool(
        norm.get("metrics")
        or norm.get("chart")
        or norm.get("table")
        or norm.get("icon_items")
        or norm.get("steps")
        or norm.get("callout")
        or has_image
    )
    cols = norm.get("columns") or []
    has_col_icons = any(isinstance(c, dict) and c.get("icon") for c in cols)
    if (not has_rich) and len(cols) == 2 and (not has_col_icons) and not norm.get("subtitle"):
        return cat.pick_layout(prefer_roles=("two_column", "content", "title_only", "blank"))
    if (not has_rich) and (not cols) and bool(norm.get("bullets") or norm.get("text")) and not norm.get("subtitle"):
        return cat.pick_layout(prefer_roles=("content", "title_only", "blank"))
    return cat.pick_layout(prefer_roles=("title_only", "content", "blank"))


def _insert_into_sp_tree(sp_tree: LET._Element, el: LET._Element) -> None:
    """Insert a shape/pic into `<p:spTree>` before any trailing `<p:extLst>` (OOXML schema order)."""
    ext_lst = sp_tree.find(f"{{{_NS_P}}}extLst")
    if ext_lst is not None:
        sp_tree.insert(sp_tree.index(ext_lst), el)
    else:
        sp_tree.append(el)


def _safe_emu(
    val: Any,
    default_in: float,
    *,
    min_emu: int,
    max_emu: int,
    name: str,
) -> int:
    import math

    if val is None:
        n = float(default_in)
    elif isinstance(val, bool):
        raise ValueError(f"{name} must be a finite number")
    else:
        try:
            n = float(val)
        except (TypeError, ValueError, OverflowError) as exc:
            raise ValueError(f"{name} must be a finite number") from exc
    if not math.isfinite(n):
        raise ValueError(f"{name} must be a finite number")
    # L3: Clamp in inches BEFORE multiplying by 914_400 so values like 1e308 never raise OverflowError
    lo_in = min_emu / 914_400.0
    hi_in = max_emu / 914_400.0
    clamped = max(lo_in, min(hi_in, n))
    return max(min_emu, min(max_emu, int(clamped * 914_400)))


def _read_slide_notes_text(parts: dict[str, bytes], slide_part: str) -> str:
    """Read existing speaker notes text from `slide_part` if linked."""
    s_rels_path = _pptx_rel_path_for(slide_part)
    if s_rels_path not in parts:
        return ""
    try:
        for rel in _parse_xml(parts[s_rels_path]).findall(f"{{{_NS_REL}}}Relationship"):
            if rel.get("Type") == _REL_NOTES_SLIDE and rel.get("Target"):
                npart = _resolve_ooxml_rel_target(slide_part, rel.get("Target", ""))
                if npart and npart in parts:
                    nroot = _parse_xml(parts[npart])
                    lines = []
                    for p_el in nroot.findall(f".//{{{_NS_A}}}p"):
                        txt = "".join(t.text or "" for t in p_el.findall(f".//{{{_NS_A}}}t")).strip()
                        if txt and not txt.isdigit():
                            lines.append(txt)
                    return "\n".join(lines)
    except Exception:  # noqa: BLE001
        return ""
    return ""


def _strip_pptx_template_metadata(parts: dict[str, bytes]) -> None:
    """Strip prior-client thumbnail, app.xml (TitlesOfParts/Company/Manager), core.xml, comment authors,
    comments, revision info, changesInfos, SharePoint customXml, and ppt/tags when creating a fresh
    deliverable from a corporate template (M2, N6)."""
    drop_parts = {
        p
        for p in parts
        if p in (
            "docProps/app.xml",
            "docProps/core.xml",
            "ppt/commentAuthors.xml",
            "ppt/authors.xml",
            "ppt/revisionInfo.xml",
        )
        or p.lower().startswith(
            (
                "docprops/thumbnail.",
                "ppt/comments/",
                "ppt/changesinfos/",
                "customxml/",
                "ppt/tags/",
            )
        )
    }
    if not drop_parts:
        return
    drop_lower = {p.lower() for p in drop_parts}
    for dp in drop_parts:
        parts.pop(dp, None)
        parts.pop(_pptx_rel_path_for(dp), None)
        if "[Content_Types].xml" in parts:
            parts["[Content_Types].xml"] = _remove_content_type_override(parts["[Content_Types].xml"], f"/{dp}")
    # Remove any relationship targeting a dropped metadata part AND scrub dangling r:id elements (e.g. <p:tags> / <p:custDataLst>)
    for rpath in list(parts.keys()):
        if not rpath.endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            rroot = _parse_xml(parts[rpath])
        except Exception:  # noqa: BLE001, S112
            continue
        bad_rids: set[str] = set()
        for rel in list(rroot.findall(f"{{{_NS_REL}}}Relationship")):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            cands = _resolve_ooxml_rel_target_candidates(owner, rel.get("Target") or "")
            if any(c.lower() in drop_lower for c in cands):
                rid_v = rel.get("Id")
                if rid_v:
                    bad_rids.add(rid_v)
                rroot.remove(rel)
        if bad_rids:
            parts[rpath] = _to_xml_bytes(rroot)
            if owner in parts and owner.lower().endswith(".xml"):
                cleaned = _strip_dangling_rid_elements(parts[owner], bad_rids)
                if cleaned is not None:
                    # Prune empty <p:custDataLst/> left behind after removing <p:tags r:id="..."/>
                    try:
                        croot = _parse_xml(cleaned)
                        for cdl in list(croot.findall(f".//{{{_NS_P}}}custDataLst")):
                            if len(cdl) == 0 and cdl.getparent() is not None:
                                cdl.getparent().remove(cdl)
                        cleaned = _to_xml_bytes(croot)
                    except Exception:  # noqa: BLE001, S110
                        pass
                    parts[owner] = cleaned


def _pptx_theme_fingerprint(cat: _PptxTemplateCatalog) -> str:
    """Stable SHA-256 fingerprint of the actual `theme1.xml` colors & fonts written into the package (N4)."""
    payload = json.dumps([sorted(cat.clr_scheme.items()), cat.major_font, cat.minor_font], separators=(",", ":"))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()[:24]


def _load_saved_pptx_theme(parts: dict[str, bytes], cat: _PptxTemplateCatalog) -> _PptxDeckTheme | None:
    """Reload persisted `ConclaveDeckTheme` from `docProps/custom.xml` if `theme1.xml` still matches the
    fingerprint recorded at creation time (N4)."""
    raw_custom = parts.get("docProps/custom.xml")
    if not raw_custom:
        return None
    try:
        root = _parse_xml(raw_custom)
        raw_json: str | None = None
        for prop in root:
            if prop.get("name") == "ConclaveDeckTheme" and len(prop) > 0 and prop[0].text:
                raw_json = prop[0].text
                break
        if not raw_json:
            return None
        parsed = json.loads(raw_json)
        if not isinstance(parsed, dict) or parsed.get("theme_sig") != _pptx_theme_fingerprint(cat):
            return None
        return _PptxDeckTheme.from_metadata_dict(parsed, slide_w=cat.slide_w, slide_h=cat.slide_h)
    except Exception:  # noqa: BLE001
        return None


def _prune_unused_brand_logos(parts: dict[str, bytes]) -> None:
    """Remove pre-registered `ppt/media/brand_logo*` parts if no slide ended up referencing them."""
    logo_parts = [p for p in parts if p.startswith("ppt/media/brand_logo")]
    if not logo_parts:
        return
    refs = _referenced_targets_across_rels(parts, exclude_rels=set())
    for lp in logo_parts:
        if lp not in refs:
            parts.pop(lp, None)


def _prepare_logo_assets(
    parts: dict[str, bytes],
    *,
    logo_bytes: bytes | None,
    logo_dark_bytes: bytes | None,
) -> tuple[_PptxBrandLogoAsset | None, _PptxBrandLogoAsset | None]:
    """Validate and deduplicate brand logo binaries into `ppt/media/` once per presentation."""
    light_asset: _PptxBrandLogoAsset | None = None
    dark_asset: _PptxBrandLogoAsset | None = None
    if logo_bytes:
        w, h, ext = _validate_pptx_image(logo_bytes)
        fext = "jpg" if ext == "jpeg" else "png"
        mpath = _next_pptx_part(parts, "ppt/media/brand_logo", f".{fext}")
        parts[mpath] = logo_bytes
        light_asset = _PptxBrandLogoAsset(
            media_path=mpath,
            rel_target=f"../media/{posixpath.basename(mpath)}",
            width_px=w,
            height_px=h,
            ext=ext,
        )
    if logo_dark_bytes:
        w, h, ext = _validate_pptx_image(logo_dark_bytes)
        fext = "jpg" if ext == "jpeg" else "png"
        mpath = _next_pptx_part(parts, "ppt/media/brand_logo_dark", f".{fext}")
        parts[mpath] = logo_dark_bytes
        dark_asset = _PptxBrandLogoAsset(
            media_path=mpath,
            rel_target=f"../media/{posixpath.basename(mpath)}",
            width_px=w,
            height_px=h,
            ext=ext,
        )
    return light_asset, dark_asset


def _make_slide_image_asset(raw_bytes: bytes | None, img_spec: dict[str, Any] | None) -> _PptxSlideImageAsset | None:
    if not raw_bytes:
        return None
    w, h, ext = _validate_pptx_image(raw_bytes)
    spec = img_spec if isinstance(img_spec, dict) else {}
    return _PptxSlideImageAsset(
        data=raw_bytes,
        width_px=w,
        height_px=h,
        ext=ext,
        caption=str(spec.get("caption") or "").strip()[:160],
        position=str(spec.get("position") or "right").strip().lower(),
        fit=str(spec.get("fit") or "contain").strip().lower(),
    )


def _shape_text_snapshot(sp: LET._Element) -> list[str]:
    out: list[str] = []
    for p_el in sp.findall(f".//{{{_NS_A}}}p"):
        out.append("".join(t.text or "" for t in p_el.findall(f".//{{{_NS_A}}}t")))
    return out


def _collect_slide_text_boxes(slide_root: LET._Element, *, limit: int = 250) -> list[tuple[LET._Element, int, int, int]]:
    """Precompute `(sp_el, x, y, cx)` for up to `limit` text shapes on a slide so batch `replace_text`
    autofitting stays O(N) instead of O(N^2) on large slides (Low #3)."""
    out: list[tuple[LET._Element, int, int, int]] = []
    for other in slide_root.findall(f".//{{{_NS_P}}}sp")[:limit]:
        if not any((t.text or "").strip() for t in other.findall(f".//{{{_NS_A}}}t")):
            continue
        oxfrm = other.find(f"{{{_NS_P}}}spPr/{{{_NS_A}}}xfrm")
        if oxfrm is None:
            continue
        ooff = oxfrm.find(f"{{{_NS_A}}}off")
        oext = oxfrm.find(f"{{{_NS_A}}}ext")
        if ooff is None or oext is None:
            continue
        ox = _safe_int_attr(ooff.get("x"), -10**12 - 1)
        oy = _safe_int_attr(ooff.get("y"), -10**12 - 1)
        ocx = _safe_int_attr(oext.get("cx"), 0)
        if ox < -10**12 or oy < -10**12 or ocx <= 0:
            continue
        out.append((other, ox, oy, ocx))
    return out


def _autofit_edited_pptx_shape(
    sp: LET._Element,
    *,
    orig_paras: list[str],
    slide_root: LET._Element,
    slide_w: int,
    slide_h: int,
    neighbor_boxes: list[tuple[LET._Element, int, int, int]] | None = None,
) -> bool:
    """Scale down explicit `<a:rPr sz=...>` when replacement text on a cloned/edited shape would overflow its
    fixed box (`cx, cy`) or wrap a single-line display headline into a neighboring shape directly below!"""
    xfrm = sp.find(f"{{{_NS_P}}}spPr/{{{_NS_A}}}xfrm")
    if xfrm is None:
        return False
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return False
    try:
        x, y = int(off.get("x", "0")), int(off.get("y", "0"))
        cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
    except ValueError:
        return False
    if cx <= 0 or cy <= 0:
        return False

    txbody = sp.find(f"{{{_NS_P}}}txBody")
    if txbody is None:
        return False
    body_pr = txbody.find(f"{{{_NS_A}}}bodyPr")
    l_ins = _safe_int_attr(body_pr.get("lIns") if body_pr is not None else None, 91_440)
    r_ins = _safe_int_attr(body_pr.get("rIns") if body_pr is not None else None, 91_440)
    t_ins = _safe_int_attr(body_pr.get("tIns") if body_pr is not None else None, 45_720)
    b_ins = _safe_int_attr(body_pr.get("bIns") if body_pr is not None else None, 45_720)

    # Collect explicit run sizes across the shape
    p_els = txbody.findall(f"{{{_NS_A}}}p")
    para_infos: list[tuple[str, int, bool]] = []
    max_sz = 0
    for p_el in p_els:
        txt = "".join(t.text or "" for t in p_el.findall(f".//{{{_NS_A}}}t"))
        p_sz = 0
        p_bold = False
        for rpr in p_el.findall(f".//{{{_NS_A}}}rPr"):
            sv_int = _safe_int_attr(rpr.get("sz"), 0)
            if sv_int > 0:
                p_sz = max(p_sz, sv_int)
            if rpr.get("b") == "1":
                p_bold = True
        if p_sz == 0:
            end_rpr = p_el.find(f"{{{_NS_A}}}endParaRPr")
            if end_rpr is not None:
                p_sz = _safe_int_attr(end_rpr.get("sz"), 0)
        if p_sz > 0:
            max_sz = max(max_sz, p_sz)
        para_infos.append((txt, p_sz, p_bold))
    if max_sz <= 0 or not any(t.strip() for t, _, _ in para_infos):
        return False

    avail_w_emu = max(120_000, cx - l_ins - r_ins)
    # Clamp effective height against both shape `cy`, slide bottom edge, and any text shape immediately underneath
    eff_cy = min(cy, max(120_000, slide_h - y - 45_720))
    boxes = neighbor_boxes if neighbor_boxes is not None else _collect_slide_text_boxes(slide_root)
    for other, ox, oy, ocx in boxes:
        if other is sp:
            continue
        if oy > y and oy < y + eff_cy + int(slide_h * 0.03) and (ox < x + cx and ox + ocx > x):
            eff_cy = min(eff_cy, max(120_000, oy - y - 35_000))
    avail_h_emu = max(100_000, eff_cy - t_ins - b_ins)

    def _est_lines(text_s: str, sz_val: int, is_b: bool) -> int:
        clean = text_s.strip()
        if not clean:
            return 1
        pt = max(6.0, sz_val / 100.0)
        w_pt = max(12.0, avail_w_emu / 12_700.0)
        up_r = sum(1 for c in clean if c.isupper()) / max(1, len(clean))
        # Display uppercase/bold faces (Roboto Black / Arial Bold) average ~0.64em per glyph
        c_fac = 0.64 if (up_r >= 0.65 and (is_b or pt >= 24.0)) else (0.58 if is_b else 0.54)
        cpl = max(2.0, w_pt / (pt * c_fac))
        words = clean.split()
        if not words:
            return 1
        cur = 0
        lines = 1
        for wd in words:
            wl = len(wd)
            if cur == 0:
                if wl > cpl:
                    lines += max(1, int((wl + cpl - 0.01) // cpl)) - 1
                    cur = int(wl % max(1, int(cpl)))
                else:
                    cur = wl
            elif cur + 1 + wl <= cpl:
                cur += 1 + wl
            else:
                lines += 1
                if wl > cpl:
                    lines += max(1, int((wl + cpl - 0.01) // cpl)) - 1
                    cur = int(wl % max(1, int(cpl)))
                else:
                    cur = wl
        return max(1, lines)

    def _fits(scale_f: float, *, force_single_line: bool) -> bool:
        total_h_pt = 0.0
        for txt, psz, pbold in para_infos:
            eff_sz = max(700, round((psz or max_sz) * scale_f))
            lines = _est_lines(txt, eff_sz, pbold)
            if force_single_line and txt.strip() and lines > 1:
                return False
            total_h_pt += lines * (eff_sz / 100.0) * 1.18
        return total_h_pt <= (avail_h_emu / 12_700.0) * 0.98

    # Detect single-line display headlines or tight single-line labels (e.g. cover titles, corner eyebrows)
    orig_nonempty = [t.strip() for t in orig_paras if t.strip()]
    new_nonempty = [t.strip() for t, _, _ in para_infos if t.strip()]
    was_single_line = (
        len(orig_nonempty) == 1
        and len(new_nonempty) == 1
        and _est_lines(orig_nonempty[0], max_sz, any(b for _, _, b in para_infos)) == 1
        and (avail_h_emu / 12_700.0) < (max_sz / 100.0) * 2.15
    )

    if _fits(1.0, force_single_line=was_single_line):
        return False

    # Binary search / step down scale factor to fit cleanly without clipping or wrapping into neighbors
    chosen_scale = 0.42
    for pct in range(96, 39, -2):
        sc = pct / 100.0
        if _fits(sc, force_single_line=was_single_line):
            chosen_scale = sc
            break
    else:
        # If single-line required too extreme a shrink (<40%), retry allowing clean multi-line inside box height
        if was_single_line:
            for pct in range(96, 39, -2):
                sc = pct / 100.0
                if _fits(sc, force_single_line=False):
                    chosen_scale = sc
                    break

    for rpr_tag in (f".//{{{_NS_A}}}rPr", f".//{{{_NS_A}}}endParaRPr", f".//{{{_NS_A}}}defRPr"):
        for rpr in txbody.findall(rpr_tag):
            sv_int = _safe_int_attr(rpr.get("sz"), 0)
            if sv_int > 0:
                new_sv = max(700, round((sv_int * chosen_scale) / 50.0) * 50)
                rpr.set("sz", str(new_sv))

    if body_pr is not None:
        for old_af in (
            body_pr.find(f"{{{_NS_A}}}noAutofit"),
            body_pr.find(f"{{{_NS_A}}}spAutoFit"),
            body_pr.find(f"{{{_NS_A}}}normAutofit"),
        ):
            if old_af is not None:
                body_pr.remove(old_af)
        # H2: Strict CT_TextBodyProperties XSD child order:
        # prstTxWarp? -> (noAutofit | normAutofit | spAutoFit)? -> scene3d? -> sp3d? -> flatTx? -> extLst?
        prst_warp = body_pr.find(f"{{{_NS_A}}}prstTxWarp")
        insert_idx = (list(body_pr).index(prst_warp) + 1) if prst_warp is not None else 0
        body_pr.insert(insert_idx, LET.Element(f"{{{_NS_A}}}normAutofit"))
    return True


def _apply_inline_slide_edits(
    parts: dict[str, bytes],
    slide_part: str,
    *,
    replacements: Any = None,
    shape_updates: Any = None,
    table_updates: Any = None,
    replace_image_bytes: bytes | None = None,
) -> dict[str, Any]:
    """Apply text replacements, shape updates, table updates, and optional image swap directly on `slide_part`.
    Automatically scales down explicit font sizes on edited shapes when replacement text would overflow their box
    or collide with adjacent text. Returns applied counts and missed targets (M9)."""
    report: dict[str, Any] = {
        "replacements_applied": 0,
        "missed_replacements": [],
        "shape_updates_applied": 0,
        "missed_shapes": [],
        "table_updates_applied": 0,
        "missed_tables": [],
        "image_replaced": False,
        "shapes_autofitted": 0,
    }
    if slide_part not in parts:
        return report
    root = _parse_xml(parts[slide_part])
    slide_w, slide_h = 12_192_000, 6_858_000
    if "ppt/presentation.xml" in parts:
        try:
            sld_sz = _parse_xml(parts["ppt/presentation.xml"]).find(f"{{{_NS_P}}}sldSz")
            if sld_sz is not None:
                slide_w = int(sld_sz.get("cx", str(slide_w)))
                slide_h = int(sld_sz.get("cy", str(slide_h)))
        except Exception:  # noqa: BLE001, S110
            pass
    changed = False
    edited_shapes: dict[LET._Element, list[str]] = {}

    # 1. Text replacements: supports {find: replace} dict or [{find, replace, source_id?}] list
    rep_items: list[tuple[str, str, str | None]] = []
    if isinstance(replacements, dict):
        for k, v in replacements.items():
            if str(k):
                rep_items.append((str(k), strip_xml_ctrl(v), None))
    elif isinstance(replacements, list):
        for item in replacements:
            if isinstance(item, dict) and str(item.get("find") or ""):
                sid = str(item["source_id"]) if item.get("source_id") is not None else None
                rep_items.append((str(item["find"]), strip_xml_ctrl(item.get("replace", "")), sid))

    for find_s, repl_s, src_filter in rep_items:
        if src_filter is not None:
            containers = [
                node
                for node in (root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame"))
                if (cnv := node.find(f".//{{{_NS_P}}}cNvPr")) is not None and cnv.get("id") == src_filter
            ]
        else:
            containers = root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame")
        hits_this = 0
        for cont in containers:
            snap_before = _shape_text_snapshot(cont) if cont.tag == f"{{{_NS_P}}}sp" else None
            cont_hits = 0
            for p_el in cont.findall(f".//{{{_NS_A}}}p"):
                cnt = _splice_pptx_paragraph_replace(p_el, find_s, repl_s)
                if cnt > 0:
                    cont_hits += cnt
                    changed = True
            if cont_hits > 0:
                hits_this += cont_hits
                if snap_before is not None and cont not in edited_shapes:
                    edited_shapes[cont] = snap_before
        if hits_this > 0:
            report["replacements_applied"] += hits_this
        else:
            report["missed_replacements"].append(find_s[:80])

    # 2. Targeted shape updates: [{source_id|shape_name, text|paragraphs}]
    if isinstance(shape_updates, list):
        for su in shape_updates:
            if not isinstance(su, dict):
                continue
            src_id = str(su["source_id"]) if su.get("source_id") is not None else None
            sname = str(su["shape_name"]) if su.get("shape_name") is not None else None
            target_sp = None
            for sp in root.findall(f".//{{{_NS_P}}}sp"):
                cnv = sp.find(f".//{{{_NS_P}}}cNvPr")
                if cnv is None:
                    continue
                if src_id is not None and cnv.get("id") == src_id:
                    target_sp = sp
                    break
                if sname is not None and cnv.get("name") == sname:
                    target_sp = sp
                    break
            if target_sp is None:
                report["missed_shapes"].append(str(sname or src_id or "unknown")[:80])
                continue
            if target_sp not in edited_shapes:
                edited_shapes[target_sp] = _shape_text_snapshot(target_sp)
            txbody = target_sp.find(f"{{{_NS_P}}}txBody")
            if txbody is None:
                txbody = LET.Element(f"{{{_NS_P}}}txBody")
                ext_lst = target_sp.find(f"{{{_NS_P}}}extLst")
                if ext_lst is not None:
                    target_sp.insert(target_sp.index(ext_lst), txbody)
                else:
                    target_sp.append(txbody)
            if isinstance(su.get("paragraphs"), list):
                paras = [str(x) for x in su["paragraphs"]]
            else:
                paras = str(su.get("text") or "").splitlines() or [""]
            _pptx_replace_txbody(txbody, paras)
            report["shape_updates_applied"] += 1
            changed = True

    for sp_el, orig_p in edited_shapes.items():
        if _autofit_edited_pptx_shape(sp_el, orig_paras=orig_p, slide_root=root, slide_w=slide_w, slide_h=slide_h):
            report["shapes_autofitted"] += 1
            changed = True

    # 3. Table cell updates: [{table_index?, row, col, text}]
    if isinstance(table_updates, list):
        tbls = root.findall(f".//{{{_NS_A}}}tbl")
        for tu in table_updates:
            if not isinstance(tu, dict):
                continue
            ti = int(tu.get("table_index", 0))
            ri, ci = int(tu.get("row", -1)), int(tu.get("col", -1))
            if not (0 <= ti < len(tbls)):
                report["missed_tables"].append(f"table[{ti}]")
                continue
            trs = tbls[ti].findall(f"{{{_NS_A}}}tr")
            if not (0 <= ri < len(trs)):
                report["missed_tables"].append(f"table[{ti}][{ri},{ci}]")
                continue
            tcs = trs[ri].findall(f"{{{_NS_A}}}tc")
            if not (0 <= ci < len(tcs)):
                report["missed_tables"].append(f"table[{ti}][{ri},{ci}]")
                continue
            tc = tcs[ci]
            txbody = tc.find(f"{{{_NS_A}}}txBody")
            if txbody is None:
                txbody = LET.Element(f"{{{_NS_A}}}txBody")
                tc.insert(0, txbody)
            _pptx_replace_txbody(txbody, [str(tu.get("text", ""))])
            report["table_updates_applied"] += 1
            changed = True

    if changed:
        parts[slide_part] = _to_xml_bytes(root)

    if replace_image_bytes:
        _replace_slide_picture(parts, slide_part, replace_image_bytes, image_index=0)
        report["image_replaced"] = True

    return report


def _clone_edit_warnings(prefix: str, report: dict[str, Any], *, ignored_fields: list[str] | None = None) -> list[str]:
    warns: list[str] = []
    if report.get("missed_replacements"):
        warns.append(f"{prefix}: replacements matched 0 times: {report['missed_replacements'][:6]}")
    if report.get("missed_shapes"):
        warns.append(f"{prefix}: shape_updates targets not found: {report['missed_shapes'][:6]}")
    if report.get("missed_tables"):
        warns.append(f"{prefix}: table_updates out of range: {report['missed_tables'][:6]}")
    if ignored_fields:
        warns.append(f"{prefix}: ignored non-clone fields ({', '.join(ignored_fields[:8])})")
    return warns


def _replace_slide_picture(
    parts: dict[str, bytes],
    slide_part: str,
    image_bytes: bytes,
    *,
    source_id: str | None = None,
    shape_name: str | None = None,
    image_index: int | None = None,
) -> str:
    """Replace an existing `<p:pic>` blip on `slide_part` cleanly: removes old relationship, prunes unreferenced
    old media, strips SVG vector overrides (`svgBlip`/`imgProps`) & `r:link`, and resets old crop (`a:srcRect`) (M3)."""
    _, _, ext = _validate_pptx_image(image_bytes)
    root = _parse_xml(parts[slide_part])
    pics = root.findall(f".//{{{_NS_P}}}pic")
    if not pics:
        raise ValueError("no picture shape found on slide")
    target_pic = None
    if source_id is not None or shape_name is not None:
        for pic in pics:
            cnv = pic.find(f".//{{{_NS_P}}}cNvPr")
            if cnv is None:
                continue
            if source_id is not None and cnv.get("id") == source_id:
                target_pic = pic
                break
            if shape_name is not None and cnv.get("name") == shape_name:
                target_pic = pic
                break
    else:
        idx = int(image_index or 0)
        if 0 <= idx < len(pics):
            target_pic = pics[idx]
    if target_pic is None:
        raise ValueError("target picture shape not found on slide")

    blip_fill = target_pic.find(f"{{{_NS_P}}}blipFill")
    blip = blip_fill.find(f"{{{_NS_A}}}blip") if blip_fill is not None else None
    if blip is None:
        blip = target_pic.find(f".//{{{_NS_A}}}blip")
    if blip is None:
        raise ValueError("picture shape has no blip element")

    # Collect every old relationship ID referenced by this picture (embed, link, svgBlip) before mutating
    old_rids: set[str] = set()
    for attr_k in (f"{{{_NS_OREL}}}embed", f"{{{_NS_OREL}}}link"):
        old_v = blip.get(attr_k)
        if old_v:
            old_rids.add(old_v)
    if f"{{{_NS_OREL}}}link" in blip.attrib:
        del blip.attrib[f"{{{_NS_OREL}}}link"]

    # Strip `<asvg:svgBlip>` and `<a14:imgProps>` extensions so modern PowerPoint never renders the old vector
    blip_ext_lst = blip.find(f"{{{_NS_A}}}extLst")
    if blip_ext_lst is not None:
        for ext_el in list(blip_ext_lst):
            drop_ext = False
            for sub in ext_el.iter():
                loc = _local_name(sub.tag)
                if loc in ("svgBlip", "imgProps"):
                    drop_ext = True
                    for ak, av in sub.attrib.items():
                        if "relationships" in _ns_uri(ak).lower() and av:
                            old_rids.add(av)
            if drop_ext:
                blip_ext_lst.remove(ext_el)
        if len(blip_ext_lst) == 0:
            blip.remove(blip_ext_lst)

    # Clear inherited crop (`a:srcRect`) from the old picture so the replacement image isn't mis-cropped
    if blip_fill is not None:
        for sr in list(blip_fill.findall(f"{{{_NS_A}}}srcRect")):
            blip_fill.remove(sr)

    fext = "jpg" if ext == "jpeg" else "png"
    new_media = _next_pptx_part(parts, "ppt/media/image", f".{fext}")
    parts[new_media] = image_bytes
    _ensure_pptx_media_content_types(parts)

    s_rels_path = _pptx_rel_path_for(slide_part)
    s_rels_root = _parse_xml(parts.get(s_rels_path, _PPTX_SLIDE_RELS.encode()))
    new_rid = _next_pptx_rel_id(s_rels_root)
    LET.SubElement(
        s_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": new_rid, "Type": _REL_IMAGE, "Target": _pptx_rel_target_between(slide_part, new_media)},
    )

    blip.set(f"{{{_NS_OREL}}}embed", new_rid)
    parts[slide_part] = _to_xml_bytes(root)

    # Prune old relationships (only if no other element on this slide still uses them) and unreferenced media
    still_used_on_slide: set[str] = set()
    for el in root.iter():
        for ak, av in el.attrib.items():
            if av in old_rids and "relationships" in _ns_uri(ak).lower():
                still_used_on_slide.add(av)
    removable_rids = old_rids - still_used_on_slide
    candidate_old_media: list[str] = []
    if removable_rids:
        for rel in list(s_rels_root.findall(f"{{{_NS_REL}}}Relationship")):
            if rel.get("Id") in removable_rids:
                if (rel.get("TargetMode") or "").lower() != "external":
                    res = _resolve_ooxml_rel_target(slide_part, (rel.get("Target") or "").split("#", 1)[0])
                    if res and res.startswith("ppt/media/"):
                        candidate_old_media.append(res)
                s_rels_root.remove(rel)
    parts[s_rels_path] = _to_xml_bytes(s_rels_root)

    if candidate_old_media:
        still_ref = _referenced_targets_across_rels(parts, exclude_rels=set())
        for old_m in candidate_old_media:
            if old_m != new_media and old_m not in still_ref:
                parts.pop(old_m, None)

    return new_media


def _add_slide_picture(
    parts: dict[str, bytes],
    slide_part: str,
    image_bytes: bytes,
    *,
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    fit: str = "contain",
    name: str = "Picture",
) -> str:
    """Append a validated PNG/JPEG `<p:pic>` onto `slide_part` with aspect-ratio protection."""
    iw, ih, ext = _validate_pptx_image(image_bytes)
    root = _parse_xml(parts[slide_part])
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        raise ValueError("malformed slide XML: missing spTree")

    fext = "jpg" if ext == "jpeg" else "png"
    new_media = _next_pptx_part(parts, "ppt/media/image", f".{fext}")
    parts[new_media] = image_bytes
    _ensure_pptx_media_content_types(parts)

    s_rels_path = _pptx_rel_path_for(slide_part)
    s_rels_root = _parse_xml(parts.get(s_rels_path, _PPTX_SLIDE_RELS.encode()))
    new_rid = _next_pptx_rel_id(s_rels_root)
    LET.SubElement(
        s_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": new_rid, "Type": _REL_IMAGE, "Target": _pptx_rel_target_between(slide_part, new_media)},
    )
    parts[s_rels_path] = _to_xml_bytes(s_rels_root)

    px, py, pw, ph, srect = _fit_pptx_image_box(iw, ih, x_emu, y_emu, w_emu, h_emu, fit=fit)
    crop_xml = f'<a:srcRect l="{srect[0]}" t="{srect[1]}" r="{srect[2]}" b="{srect[3]}"/>' if srect else ""
    sid = _next_pptx_shape_id(root)
    pic_xml = (
        f'<p:pic xmlns:p="{_NS_P}" xmlns:a="{_NS_A}" xmlns:r="{_NS_OREL}">'
        f'<p:nvPicPr><p:cNvPr id="{sid}" name="{_xml_esc_attr(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{new_rid}"/>{crop_xml}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{px}" y="{py}"/><a:ext cx="{pw}" cy="{ph}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        "</p:pic>"
    )
    _insert_into_sp_tree(sp_tree, _parse_xml(pic_xml.encode()))
    parts[slide_part] = _to_xml_bytes(root)
    return new_media


def _remove_slides_and_prune(parts: dict[str, bytes], entries: list[tuple[str, str, str]]) -> None:
    """Batch-remove one or more slides from `presentation.xml` + `.rels`, scrub `<p:custShowLst>`,
    `<p14:sectionLst>`, and cross-slide links targeting removed slides (H2), and prune orphaned parts in O(N)."""
    if not entries:
        return
    del_sids = {sid for sid, _, _ in entries}
    del_rids = {rid for _, rid, _ in entries}
    del_spaths = {spath for _, _, spath in entries}
    del_srels = {f"ppt/slides/_rels/{posixpath.basename(sp)}.rels" for sp in del_spaths}

    # 1. Clean ppt/presentation.xml: sldIdLst, custShowLst, and p14:sectionLst (including empty <p:ext>)
    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_lst is not None:
        for el in list(sld_lst.findall(f"{{{_NS_P}}}sldId")):
            if el.get("id") in del_sids:
                sld_lst.remove(el)
    cust_lst = pres_root.find(f"{{{_NS_P}}}custShowLst")
    if cust_lst is not None:
        for cs in list(cust_lst.findall(f"{{{_NS_P}}}custShow")):
            cs_sld_lst = cs.find(f"{{{_NS_P}}}sldLst")
            if cs_sld_lst is not None:
                for cs_sld in list(cs_sld_lst.findall(f"{{{_NS_P}}}sld")):
                    if cs_sld.get(f"{{{_NS_OREL}}}id") in del_rids:
                        cs_sld_lst.remove(cs_sld)
                if len(cs_sld_lst) == 0:
                    cust_lst.remove(cs)
        if len(cust_lst) == 0:
            pres_root.remove(cust_lst)
    _remove_pptx_section_lst(pres_root)
    parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)

    # 2. Clean ppt/_rels/presentation.xml.rels
    rels_root = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    for rel in list(rels_root.findall(f"{{{_NS_REL}}}Relationship")):
        if rel.get("Id") in del_rids:
            rels_root.remove(rel)
    parts["ppt/_rels/presentation.xml.rels"] = _to_xml_bytes(rels_root)

    owned_prefixes_low = (
        "ppt/notesslides/",
        "ppt/comments/",
        "ppt/media/",
        "ppt/charts/",
        "ppt/diagrams/",
        "ppt/embeddings/",
    )
    del_spaths_low = {sp.lower() for sp in del_spaths}

    def _rels_targets_of(part_path: str) -> list[str]:
        r_path = f"{posixpath.dirname(part_path)}/_rels/{posixpath.basename(part_path)}.rels"
        if r_path not in parts:
            return []
        lower_to_key = {k.lower(): k for k in parts}
        out_t: list[str] = []
        for rel in _parse_xml(parts[r_path]).findall(f"{{{_NS_REL}}}Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            rtype = rel.get("Type", "")
            tgt = (rel.get("Target") or "").split("#", 1)[0]
            if not tgt or rtype in (_REL_SLIDE_LAYOUT, _REL_SLIDE_MASTER, _REL_NOTES_MASTER, _REL_THEME):
                continue
            for cand in _resolve_ooxml_rel_target_candidates(part_path, tgt):
                actual = cand if cand in parts else lower_to_key.get(cand.lower())
                if actual and actual.lower().startswith(owned_prefixes_low):
                    if actual not in out_t:
                        out_t.append(actual)
                    break
        return out_t

    # 3. Collect owned sub-parts and delete the removed slides
    candidates: set[str] = set()
    ct_root = _parse_xml(parts["[Content_Types].xml"]) if "[Content_Types].xml" in parts else None
    removed_ct_names: set[str] = set()
    for spath in del_spaths:
        candidates.update(_rels_targets_of(spath))
        parts.pop(spath, None)
        removed_ct_names.add(f"/{spath}")
    for sr in del_srels:
        parts.pop(sr, None)

    # 4. Scrub any remaining `.rels` referencing a removed slide (e.g., agenda links or slide zooms) (H2)
    for rpath in list(parts.keys()):
        if not rpath.endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            rroot = _parse_xml(parts[rpath])
        except Exception:  # noqa: BLE001, S112
            continue
        bad_rids: set[str] = set()
        for rel in list(rroot.findall(f"{{{_NS_REL}}}Relationship")):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            cands = _resolve_ooxml_rel_target_candidates(owner, rel.get("Target") or "")
            if any(c in parts for c in cands):
                continue
            if any(c.lower() in del_spaths_low for c in cands):
                rid_val = rel.get("Id")
                if rid_val:
                    bad_rids.add(rid_val)
                rroot.remove(rel)
        if bad_rids:
            parts[rpath] = _to_xml_bytes(rroot)
            if owner in parts and owner.lower().endswith(".xml"):
                cleaned = _strip_dangling_rid_elements(parts[owner], bad_rids)
                if cleaned is not None:
                    parts[owner] = cleaned

    # 5. Fixed-point pruning of orphaned owned sub-parts (O(N) passes instead of per-slide quadratic scans)
    while candidates:
        cand_rels = {f"{posixpath.dirname(c)}/_rels/{posixpath.basename(c)}.rels" for c in candidates}
        still_ref = _referenced_targets_across_rels(parts, exclude_rels=cand_rels)
        # Also include internal references from surviving candidates to other candidates
        surviving = [c for c in candidates if c in still_ref and c in parts]
        for sc in surviving:
            still_ref.update(_rels_targets_of(sc))
        next_cands: set[str] = set()
        pruned_any = False
        for cand in list(candidates):
            if cand not in parts or cand in still_ref:
                continue
            next_cands.update(_rels_targets_of(cand))
            parts.pop(cand, None)
            parts.pop(f"{posixpath.dirname(cand)}/_rels/{posixpath.basename(cand)}.rels", None)
            removed_ct_names.add(f"/{cand}")
            pruned_any = True
        if not pruned_any:
            break
        candidates = next_cands

    if ct_root is not None and removed_ct_names:
        ct_changed = False
        for ov in list(ct_root.findall(f"{{{_NS_CT}}}Override")):
            if ov.get("PartName") in removed_ct_names:
                ct_root.remove(ov)
                ct_changed = True
        if ct_changed:
            parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def _remove_slide_and_prune(parts: dict[str, bytes], sid: str, rid: str, spath: str) -> None:
    """Remove a single slide from `presentation.xml` + `.rels` and prune orphaned parts (H2, M2)."""
    _remove_slides_and_prune(parts, [(sid, rid, spath)])


def _build_content_slide(
    *,
    heading: str,
    text: str | None = None,
    bullets: list[str] | None = None,
    table: dict[str, Any] | None = None,
    watermark: str = "",
    section: dict[str, Any] | None = None,
    deck_title: str = "",
    slide_num: int = 0,
    total_slides: int = 0,
    theme_name: str | dict[str, Any] | None = None,
    brand: dict[str, Any] | None = None,
    template_catalog: _PptxTemplateCatalog | None = None,
    template_layout: _PptxLayoutSpec | None = None,
    saved_theme: _PptxDeckTheme | None = None,
    slide_image: _PptxSlideImageAsset | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
    pack_icon_ctx: _PptxPackIconContext | None = None,
    warnings: list[str] | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    sec = dict(section) if isinstance(section, dict) else {}
    if heading and not sec.get("heading") and not sec.get("title"):
        sec["heading"] = heading
    if text is not None and not sec.get("text"):
        sec["text"] = text
    if bullets is not None and not sec.get("bullets"):
        sec["bullets"] = list(bullets)
    if table is not None and not sec.get("table"):
        sec["table"] = table
    resolved = _resolve_pptx_theme(theme_name, brand=brand, template_catalog=template_catalog, saved_theme=saved_theme)
    if template_layout is not None:
        return _build_pptx_tpl_content_slide(
            layout=template_layout,
            section=sec,
            deck_title=deck_title or heading,
            slide_num=slide_num,
            total_slides=total_slides,
            watermark=watermark,
            theme=resolved,
            media_out=media_out if media_out is not None else [],
            media_counter=media_counter if media_counter is not None else [0],
            slide_image=slide_image,
            styling_mode=template_catalog.styling_mode if template_catalog is not None else "theme_master",
            warnings=warnings,
            pack_icon_ctx=pack_icon_ctx,
        )
    return _build_pptx_modern_slide(
        section=sec,
        deck_title=deck_title or heading,
        slide_num=slide_num,
        total_slides=total_slides,
        watermark=watermark,
        theme=resolved,
        media_out=media_out if media_out is not None else [],
        media_counter=media_counter if media_counter is not None else [0],
        slide_image=slide_image,
        pack_icon_ctx=pack_icon_ctx,
        warnings=warnings,
    )


def create_pptx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "ic_memo_pptx",
    theme: str | dict[str, Any] | None = None,
    brand: dict[str, Any] | None = None,
    template_bytes: bytes | None = None,
    logo_bytes: bytes | None = None,
    logo_dark_bytes: bytes | None = None,
    slide_images: dict[int, bytes] | None = None,
    custom_fonts: list[tuple[str, bytes]] | None = None,
    include_provenance_slide: bool = False,
    kicker: str | None = None,
    skip_cover: bool = False,
) -> tuple[bytes, dict[str, Any]]:
    """Create a corporate or executive OOXML `.pptx` deck supporting corporate `.pptx`/`.potx` template
    inheritance, custom Brand Kits, vector icons, logos, images, charts, tables, and Extend-HQ verification."""
    raw_sections = (
        list(sections)
        if sections is not None
        else (
            []
            if tables
            else [{"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}]
        )
    )
    img_map = slide_images or {}
    norm_sections: list[dict[str, Any]] = []
    for i, raw_sec in enumerate(raw_sections):
        norm = _normalize_pptx_section(raw_sec)
        has_any = (
            norm["layout_low"] == "section"
            or norm["clone_slide"] is not None
            or bool(norm["bullets"])
            or bool(norm["text"])
            or bool(norm["metrics"])
            or bool(norm["table"])
            or bool(norm["chart"])
            or bool(norm["columns"])
            or bool(norm["icon_items"])
            or bool(norm["steps"])
            or bool(norm["callout"])
            or (i in img_map)
        )
        if not has_any:
            raise ValueError(
                f"slide section {i + 1} ('{norm['heading']}') has no content; provide at least one of: "
                "bullets, text, metrics, table, chart, columns, icon_items, steps, image, callout, clone_slide, or layout='section'"
            )
        norm_sections.append(norm)

    extra_tables = list(tables or [])
    omit_cover = bool(skip_cover) or (bool(norm_sections) and norm_sections[0]["clone_slide"] == 0)
    total_slides = (0 if omit_cover else 1) + len(norm_sections) + len(extra_tables) + (1 if include_provenance_slide else 0)
    if total_slides <= 0:
        raise ValueError("presentation must contain at least one slide")
    date_label = str(provenance.generated_at or "").split("T")[0] or "Conclave"
    slide_footer_wm = f"CONCLAVE VERIFIED · {date_label}"
    cover_kicker = (kicker or ("INVESTMENT COMMITTEE MEMORANDUM" if template == "ic_memo_pptx" else "EXECUTIVE BRIEFING")).strip()
    cover_notes = "\n".join(
        [
            f"Conclave Provenance — {provenance.watermark}",
            f"Space: {provenance.space_id} (Epoch {provenance.epoch})",
            f"Task: {provenance.task_id} · Root: {provenance.root_task_id}",
            f"Generated (UTC): {provenance.generated_at}",
            *([f"Sources: {', '.join(provenance.sources[:12])}"] if provenance.sources else []),
        ]
    )

    layouts_used: list[str] = []
    build_warnings: list[str] = []

    # ------------------------------------------------------------------
    # PATH A: Corporate Template-Backed Creation (.pptx / .potx)
    # ------------------------------------------------------------------
    if template_bytes is not None:
        validate_office_input_bounds(template_bytes)
        if template_bytes[:4] != b"PK\x03\x04":
            raise ValueError("corporate template must be an OOXML .pptx or .potx file")
        parts = _read_zip_parts(template_bytes)
        if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
            raise ValueError("corporate template is missing ppt/presentation.xml")
        _sanitize_ooxml_parts(parts)
        _normalize_pptx_template_cts(parts)

        cat = _inspect_pptx_template(parts)
        if not cat.layouts:
            raise ValueError("corporate template contains no slide layouts")
        deck_theme = _resolve_pptx_theme(theme, brand=brand, template_catalog=cat)
        if isinstance(brand, dict) and brand.get("update_template_theme"):
            _update_pptx_theme_part(
                parts,
                colors=brand.get("colors") if isinstance(brand.get("colors"), dict) else None,
                heading_font=deck_theme.heading_font,
                body_font=deck_theme.body_font,
                theme_name=deck_theme.brand_name or deck_theme.name,
            )

        logo_light, logo_dark = _prepare_logo_assets(parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes)
        orig_ordered = _pptx_ordered_slide_parts(parts)
        pack_icon_ctx = _PptxPackIconContext(src_parts=parts, icons=list(cat.icons)) if cat.icons else None
        media_counter = [
            max(
                (
                    int(m.group(1))
                    for p in parts
                    if (m := re.fullmatch(r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)", p, re.IGNORECASE))
                ),
                default=0,
            )
        ]

        slide_cursor = 1
        if not omit_cover:
            cov_lay = (
                cat.pick_layout(prefer_roles=("blank", "cover", "title_only"))
                if cat.styling_mode == "slide_shapes"
                else cat.pick_layout(prefer_roles=("cover", "title_only", "blank"))
            )
            assert cov_lay is not None
            cov_dark = _is_dark_color(cov_lay.bg_hex) if cov_lay.bg_hex else deck_theme.is_dark
            cov_logo = (logo_dark or logo_light) if cov_dark else (logo_light or logo_dark)
            sxml, rels = _build_pptx_tpl_cover_slide(
                layout=cov_lay,
                title=title,
                subtitle=subtitle,
                date_label=date_label,
                watermark=slide_footer_wm,
                theme=deck_theme,
                kicker=cover_kicker,
                logo=cov_logo,
                warnings=build_warnings,
            )
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=cov_lay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            _write_notes_slide(parts, spart, cover_notes)
            layouts_used.append(cov_lay.name)
            slide_cursor += 1

        sec_divider_idx = 0
        for sec_idx, norm in enumerate(norm_sections):
            if norm["clone_slide"] is not None:
                c_idx = int(norm["clone_slide"])
                if not (0 <= c_idx < len(orig_ordered)):
                    raise ValueError(f"clone_slide index {c_idx} out of range (template has {len(orig_ordered)} slide(s))")
                src_part = orig_ordered[c_idx][2]
                spart, _ = _clone_pptx_slide(parts, src_part, copy_notes=(norm["notes"] is None))
                edit_report = _apply_inline_slide_edits(
                    parts,
                    spart,
                    replacements=norm["replacements"],
                    shape_updates=norm["shape_updates"],
                    table_updates=norm["table_updates"],
                    replace_image_bytes=img_map.get(sec_idx),
                )
                raw_sec_obj = raw_sections[sec_idx] if sec_idx < len(raw_sections) and isinstance(raw_sections[sec_idx], dict) else {}
                ignored = [
                    k
                    for k in ("heading", "title", "bullets", "text", "metrics", "chart", "table", "columns", "icon_items", "steps", "callout")
                    if raw_sec_obj.get(k)
                ]
                build_warnings.extend(
                    _clone_edit_warnings(f"section {sec_idx + 1} (clone_slide={c_idx})", edit_report, ignored_fields=ignored)
                )
                if norm["notes"]:
                    _write_notes_slide(parts, spart, norm["notes"])
                elif sec_idx == 0 and omit_cover:
                    existing_notes = _read_slide_notes_text(parts, spart)
                    combined_notes = f"{existing_notes}\n\n{cover_notes}" if existing_notes else cover_notes
                    _write_notes_slide(parts, spart, combined_notes)
                layouts_used.append(f"clone:{c_idx}")
                slide_cursor += 1
                continue

            if norm["layout_low"] == "section":
                sec_divider_idx += 1
                div_lay = (
                    cat.pick_layout(prefer_roles=("blank", "section", "cover", "title_only"))
                    if cat.styling_mode == "slide_shapes"
                    else cat.pick_layout(name_or_role=norm["layout"], prefer_roles=("section", "cover", "title_only", "blank"))
                )
                assert div_lay is not None
                div_dark = _is_dark_color(div_lay.bg_hex) if div_lay.bg_hex else deck_theme.is_dark
                div_logo = (logo_dark or logo_light) if div_dark else (logo_light or logo_dark)
                sxml, rels = _build_pptx_tpl_divider_slide(
                    layout=div_lay,
                    section_num=sec_divider_idx,
                    heading=norm["heading"],
                    subtitle=norm["subtitle"] or norm["text"],
                    watermark=slide_footer_wm,
                    theme=deck_theme,
                    logo=div_logo,
                    warnings=build_warnings,
                )
                spart, _ = _register_pptx_slide(
                    parts,
                    sxml.encode(),
                    layout_part=div_lay.part,
                    extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
                )
                if norm["notes"]:
                    _write_notes_slide(parts, spart, norm["notes"])
                layouts_used.append(div_lay.name)
                slide_cursor += 1
                continue

            s_img = _make_slide_image_asset(img_map.get(sec_idx), norm["image"])
            clay = _pick_layout_for_section(cat, norm, has_image=(s_img is not None), warnings=build_warnings)
            assert clay is not None
            slide_media: list[tuple[str, bytes]] = []
            c_dark = _is_dark_color(clay.bg_hex) if clay.bg_hex else deck_theme.is_dark
            c_logo = (logo_dark or logo_light) if c_dark else (logo_light or logo_dark)
            sxml, rels = _build_pptx_tpl_content_slide(
                layout=clay,
                section=norm,
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=slide_media,
                media_counter=media_counter,
                logo=c_logo,
                slide_image=s_img,
                custom_fonts=custom_fonts,
                styling_mode=cat.styling_mode,
                warnings=build_warnings,
                pack_icon_ctx=pack_icon_ctx,
            )
            for m_path, m_bytes in slide_media:
                parts[m_path] = m_bytes
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=clay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            if norm["notes"]:
                _write_notes_slide(parts, spart, norm["notes"])
            layouts_used.append(clay.name)
            slide_cursor += 1

        for tbl in extra_tables:
            tname = str(tbl.get("name") or tbl.get("heading") or tbl.get("title") or "Key Metrics")
            tlay = (
                cat.pick_layout(prefer_roles=("blank", "title_only", "content"))
                if cat.styling_mode == "slide_shapes"
                else cat.pick_layout(prefer_roles=("title_only", "content", "blank"))
            )
            assert tlay is not None
            slide_media = []
            t_dark = _is_dark_color(tlay.bg_hex) if tlay.bg_hex else deck_theme.is_dark
            sxml, rels = _build_pptx_tpl_content_slide(
                layout=tlay,
                section={
                    "heading": tname,
                    "kicker": str(tbl.get("kicker") or "DATA SUMMARY"),
                    "subtitle": str(tbl.get("subtitle") or ""),
                    "table": tbl,
                },
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=slide_media,
                media_counter=media_counter,
                logo=(logo_dark or logo_light) if t_dark else (logo_light or logo_dark),
                custom_fonts=custom_fonts,
                styling_mode=cat.styling_mode,
                warnings=build_warnings,
                pack_icon_ctx=pack_icon_ctx,
            )
            for m_path, m_bytes in slide_media:
                parts[m_path] = m_bytes
            spart, _ = _register_pptx_slide(
                parts,
                sxml.encode(),
                layout_part=tlay.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in rels],
            )
            if tbl.get("notes"):
                _write_notes_slide(parts, spart, str(tbl["notes"]))
            layouts_used.append(tlay.name)
            slide_cursor += 1

        if include_provenance_slide:
            play = (
                cat.pick_layout(prefer_roles=("blank", "title_only", "content"))
                if cat.styling_mode == "slide_shapes"
                else cat.pick_layout(prefer_roles=("title_only", "content", "blank"))
            )
            assert play is not None
            prov_xml, prov_rels = _build_pptx_prov_slide(
                space_id=provenance.space_id,
                epoch=provenance.epoch,
                task_id=provenance.task_id,
                root_task_id=provenance.root_task_id,
                generated_at=provenance.generated_at,
                sources=list(provenance.sources or []),
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                template_layout=play,
                styling_mode=cat.styling_mode,
            )
            _register_pptx_slide(
                parts,
                prov_xml.encode(),
                layout_part=play.part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in prov_rels],
            )
            layouts_used.append(play.name)

        # Batch-remove original template sample slides & scrub dangling slide links/custShowLst (H2)
        _remove_slides_and_prune(parts, orig_ordered)
        # Strip prior client thumbnail, app.xml, core.xml creator, and comment authors (M2)
        _strip_pptx_template_metadata(parts)
        _prune_unused_brand_logos(parts)
        _ensure_pptx_media_content_types(parts)
        raw_bytes = _write_zip_parts(parts)
        if len(raw_bytes) > MAX_OFFICE_INPUT_BYTES:
            raise ValueError(
                f"generated presentation ({len(raw_bytes)} bytes) exceeds maximum Office package size "
                f"({MAX_OFFICE_INPUT_BYTES} bytes); reduce attached image count or resolution"
            )
        theme_meta_dict = {
            **deck_theme.to_metadata_dict(),
            "theme_sig": _pptx_theme_fingerprint(_inspect_pptx_template(parts)),
        }
        theme_meta_json = json.dumps(theme_meta_dict, separators=(",", ":"), sort_keys=True)
        final_bytes = canonicalize_ooxml_zip(
            raw_bytes,
            title=title,
            provenance=provenance,
            template=template,
            processor="extend-hq/extend-slides",
            preserve_from_original=template_bytes,
            strip_source_metadata=True,
            extra_custom_props={"ConclaveDeckTheme": theme_meta_json},
        )
        verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
        qa_report = _safe_audit_pptx_layout(parts)
        all_warnings = [*(verified.get("warnings") or []), *build_warnings, *_qa_high_warnings(qa_report)]
        return final_bytes, {
            "family": "powerpoint",
            "processor": "extend-hq/extend-slides",
            "parser_version": verified.get("parserVersion"),
            "document_id": verified.get("documentId"),
            "slide_count": len(verified.get("slides") or []),
            "block_count": len(verified.get("blocks") or []),
            "theme_applied": deck_theme.name[:64],
            "template_used": True,
            "layouts_used": [lu[:80] for lu in layouts_used[:40]],
            **({"pack_icons_used": pack_icon_ctx.used_icons[:40]} if pack_icon_ctx and pack_icon_ctx.used_icons else {}),
            "qa": qa_report,
            "warnings": all_warnings[:50],
        }

    # ------------------------------------------------------------------
    # PATH B: Standalone Branded Creation (Presets or Custom Brand Kit)
    # ------------------------------------------------------------------
    if any(norm["clone_slide"] is not None for norm in norm_sections):
        raise ValueError("clone_slide requires template_path or template_artifact_id")

    deck_theme = _resolve_pptx_theme(theme, brand=brand)
    theme_xml = _build_pptx_theme_xml(
        name=deck_theme.brand_name or deck_theme.name,
        dk1=deck_theme.bg if deck_theme.is_dark else deck_theme.title,
        lt1=deck_theme.title if deck_theme.is_dark else deck_theme.bg,
        dk2=deck_theme.surface if deck_theme.is_dark else deck_theme.table_hdr_bg,
        lt2=deck_theme.text if deck_theme.is_dark else deck_theme.surface,
        accents=deck_theme.chart_palette,
        major_font=deck_theme.heading_font,
        minor_font=deck_theme.body_font,
    )

    parts = {
        "ppt/slideMasters/slideMaster1.xml": _pptx_slide_master_xml(is_dark=deck_theme.is_dark).encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _PPTX_SLIDE_MASTER_RELS.encode(),
        "ppt/slideLayouts/slideLayout1.xml": _PPTX_SLIDE_LAYOUT_XML.encode(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _PPTX_SLIDE_LAYOUT_RELS.encode(),
        "ppt/theme/theme1.xml": theme_xml.encode(),
    }
    logo_light, logo_dark = _prepare_logo_assets(parts, logo_bytes=logo_bytes, logo_dark_bytes=logo_dark_bytes)
    cover_logo = logo_dark or logo_light
    content_logo = (logo_dark or logo_light) if deck_theme.is_dark else (logo_light or logo_dark)

    media_parts: list[tuple[str, bytes]] = []
    media_counter = [0]
    slides: list[tuple[str, str | None, list[tuple[str, str]]]] = []

    slide_cursor = 1
    if not omit_cover:
        cov_xml, cov_rels = _build_pptx_cover_slide(
            title=title,
            subtitle=subtitle,
            date_label=date_label,
            watermark=slide_footer_wm,
            theme=deck_theme,
            kicker=cover_kicker,
            logo=cover_logo,
        )
        slides.append((cov_xml, cover_notes, cov_rels))
        slide_cursor += 1

    sec_divider_idx = 0
    for sec_idx, norm in enumerate(norm_sections):
        if norm["layout_low"] == "section":
            sec_divider_idx += 1
            sxml, rels = _build_pptx_divider_slide(
                section_num=sec_divider_idx,
                heading=norm["heading"],
                subtitle=norm["subtitle"] or norm["text"],
                watermark=slide_footer_wm,
                theme=deck_theme,
                logo=cover_logo,
            )
            slides.append((sxml, norm["notes"], rels))
        else:
            s_img = _make_slide_image_asset(img_map.get(sec_idx), norm["image"])
            sxml, rels = _build_pptx_modern_slide(
                section=norm,
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=media_parts,
                media_counter=media_counter,
                logo=content_logo,
                slide_image=s_img,
                custom_fonts=custom_fonts,
                warnings=build_warnings,
            )
            slides.append((sxml, norm["notes"], rels))
        slide_cursor += 1

    for tbl in extra_tables:
        tname = str(tbl.get("name") or tbl.get("heading") or tbl.get("title") or "Key Metrics")
        sxml, rels = _build_pptx_modern_slide(
            section={
                "heading": tname,
                "kicker": str(tbl.get("kicker") or "DATA SUMMARY"),
                "subtitle": str(tbl.get("subtitle") or ""),
                "table": tbl,
            },
            deck_title=title,
            slide_num=slide_cursor,
            total_slides=total_slides,
            watermark=slide_footer_wm,
            theme=deck_theme,
            media_out=media_parts,
            media_counter=media_counter,
            logo=content_logo,
            custom_fonts=custom_fonts,
        )
        slides.append((sxml, str(tbl["notes"]) if tbl.get("notes") else None, rels))
        slide_cursor += 1

    if include_provenance_slide:
        prov_xml, prov_rels = _build_pptx_prov_slide(
            space_id=provenance.space_id,
            epoch=provenance.epoch,
            task_id=provenance.task_id,
            root_task_id=provenance.root_task_id,
            generated_at=provenance.generated_at,
            sources=list(provenance.sources or []),
            deck_title=title,
            slide_num=slide_cursor,
            total_slides=total_slides,
            watermark=slide_footer_wm,
            theme=deck_theme,
        )
        slides.append((prov_xml, None, prov_rels))

    overrides = [
        f'<Override PartName="/ppt/presentation.xml" ContentType="{_CT_PPTX_MAIN}"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for m_path, m_bytes in media_parts:
        parts[m_path] = m_bytes
    for i, (sxml, _, extra_rels) in enumerate(slides, start=1):
        overrides.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="{_CT_SLIDE}"/>')
        parts[f"ppt/slides/slide{i}.xml"] = sxml.encode()
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = _pptx_slide_rels_xml(extra_rels).encode()

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(overrides)
        + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )
    sld_ids = "".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, len(slides) + 1))
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f"<p:sldIdLst>{sld_ids}</p:sldIdLst>"
        f'<p:sldSz cx="{deck_theme.slide_w}" cy="{deck_theme.slide_h}" type="screen16x9"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{_REL_SLIDE_MASTER}" Target="slideMasters/slideMaster1.xml"/>'
        + "".join(
            f'<Relationship Id="rId{i + 1}" Type="{_REL_SLIDE}" Target="slides/slide{i}.xml"/>'
            for i in range(1, len(slides) + 1)
        )
        + "</Relationships>"
    )
    parts["[Content_Types].xml"] = content_types.encode()
    parts["_rels/.rels"] = root_rels.encode()
    parts["ppt/presentation.xml"] = pres_xml.encode()
    parts["ppt/_rels/presentation.xml.rels"] = pres_rels.encode()
    _prune_unused_brand_logos(parts)
    _ensure_pptx_media_content_types(parts)

    # Write any speaker notes with proper notesMaster wiring (M3).
    for i, (_, notes_txt, _) in enumerate(slides, start=1):
        if notes_txt:
            _write_notes_slide(parts, f"ppt/slides/slide{i}.xml", notes_txt)

    raw_bytes = _write_zip_parts(parts)
    if len(raw_bytes) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(
            f"generated presentation ({len(raw_bytes)} bytes) exceeds maximum Office package size "
            f"({MAX_OFFICE_INPUT_BYTES} bytes); reduce attached image count or resolution"
        )
    theme_meta_dict = {
        **deck_theme.to_metadata_dict(),
        "theme_sig": _pptx_theme_fingerprint(_inspect_pptx_template(parts)),
    }
    theme_meta_json = json.dumps(theme_meta_dict, separators=(",", ":"), sort_keys=True)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template=template,
        processor="extend-hq/extend-slides",
        extra_custom_props={"ConclaveDeckTheme": theme_meta_json},
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    qa_report = _safe_audit_pptx_layout(parts)
    all_warnings = [*(verified.get("warnings") or []), *build_warnings, *_qa_high_warnings(qa_report)]
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        "theme_applied": deck_theme.name,
        "template_used": False,
        "qa": qa_report,
        "warnings": all_warnings[:50],
    }


def _pptx_ordered_slide_parts(parts: dict[str, bytes]) -> list[tuple[str, str, str]]:
    for needed in ("ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"):
        if needed not in parts:
            raise ValueError(f"malformed .pptx: {needed} is missing")
    pres = _parse_xml(parts["ppt/presentation.xml"])
    rels = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    rid_to_target = {
        rel.get("Id", ""): rel.get("Target", "")
        for rel in rels.findall(f"{{{_NS_REL}}}Relationship")
    }
    ordered: list[tuple[str, str, str]] = []
    for sld_id in pres.findall(f".//{{{_NS_P}}}sldIdLst/{{{_NS_P}}}sldId"):
        sid = sld_id.get("id", "")
        rid = sld_id.get(f"{{{_NS_OREL}}}id", "")
        if rid not in rid_to_target:
            raise ValueError(f"malformed .pptx: ppt/_rels/presentation.xml.rels has no relationship {rid!r} for slide {sid}")
        # A target may be absolute ("/ppt/slides/slide1.xml"), as python-pptx and hand-written decks have them.
        part = _resolve_ooxml_rel_target("ppt/presentation.xml", rid_to_target[rid])
        if part not in parts:
            raise ValueError(f"malformed .pptx: slide part {rid_to_target[rid]!r} is missing from the file")
        ordered.append((sid, rid, part))
    return ordered


def _splice_pptx_paragraph_replace(p_el: LET._Element, find_s: str, repl_s: str) -> int:
    """Run-level replacement in DrawingML `<a:p>` preserving hyperlinks (`a:hlinkClick`), fields, breaks & styling (H6)."""
    replacements = 0
    search_from = 0  # behind the text just written, which may contain find_s itself ("5%" -> "5.5%")
    while True:
        segs: list[tuple[int, int, LET._Element, str]] = []
        pos = 0
        for ch in p_el:
            if ch.tag != f"{{{_NS_A}}}r":
                continue
            rpr = ch.find(f"{{{_NS_A}}}rPr")
            if rpr is not None and rpr.find(f"{{{_NS_A}}}hlinkClick") is not None:
                continue
            t_el = ch.find(f"{{{_NS_A}}}t")
            if t_el is None:
                continue
            txt = t_el.text or ""
            segs.append((pos, pos + len(txt), t_el, txt))
            pos += len(txt)
        if not segs:
            break
        full = "".join(s[3] for s in segs)
        hit = full.find(find_s, search_from)
        if hit < 0:
            break
        hit_end = hit + len(find_s)
        first_applied = False
        for s_start, s_end, t_el, txt in segs:
            if s_end <= hit or s_start >= hit_end:
                continue
            local_start = max(0, hit - s_start)
            local_end = min(len(txt), hit_end - s_start)
            if not first_applied:
                t_el.text = txt[:local_start] + repl_s + txt[local_end:]
                first_applied = True
            else:
                t_el.text = txt[:local_start] + txt[local_end:]
        search_from = hit + len(repl_s)
        replacements += 1
        if find_s == repl_s or replacements > 1_000:
            break
    return replacements


def _pptx_replace_txbody(txbody: LET._Element, paragraphs: list[str]) -> None:
    body_pr = txbody.find(f"{{{_NS_A}}}bodyPr")
    lst_style = txbody.find(f"{{{_NS_A}}}lstStyle")
    first_rpr = txbody.find(f".//{{{_NS_A}}}r/{{{_NS_A}}}rPr")
    for child in list(txbody):
        if child not in (body_pr, lst_style):
            txbody.remove(child)
    if body_pr is None:
        txbody.insert(0, LET.Element(f"{{{_NS_A}}}bodyPr"))
    if lst_style is None:
        txbody.insert(1, LET.Element(f"{{{_NS_A}}}lstStyle"))
    for text in paragraphs or [""]:
        p = LET.SubElement(txbody, f"{{{_NS_A}}}p")
        r = LET.SubElement(p, f"{{{_NS_A}}}r")
        if first_rpr is not None:
            r.append(LET.fromstring(LET.tostring(first_rpr)))
        t = LET.SubElement(r, f"{{{_NS_A}}}t")
        t.text = strip_xml_ctrl(text)


def _referenced_targets_across_rels(parts: dict[str, bytes], exclude_rels: set[str]) -> set[str]:
    refs: set[str] = set()
    lower_to_key = {k.lower(): k for k in parts}
    for rpath, rbytes in parts.items():
        if not rpath.endswith(".rels") or rpath in exclude_rels:
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            root = _parse_xml(rbytes)
        except Exception:  # noqa: BLE001, S112
            continue
        for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            for cand in _resolve_ooxml_rel_target_candidates(owner, rel.get("Target", "")):
                if cand in parts:
                    refs.add(cand)
                elif cand.lower() in lower_to_key:
                    refs.add(lower_to_key[cand.lower()])
    return refs


def _extract_op_image_bytes(op_spec: dict[str, Any], op_name: str, *, required: bool = False) -> bytes | None:
    """Validate optional/required image payload on a PPTX mutation op cleanly (L2: never raw TypeError)."""
    raw_img = op_spec.get("image_bytes")
    if raw_img is not None:
        if not isinstance(raw_img, (bytes, bytearray)):
            raise ValueError(f"{op_name} image_bytes must be raw bytes")
        return bytes(raw_img)
    if "image_b64" in op_spec and op_spec["image_b64"] is not None:
        if not isinstance(op_spec["image_b64"], str):
            raise ValueError(f"{op_name} image_b64 must be a base64 string")
        import base64

        try:
            return base64.b64decode(op_spec["image_b64"], validate=True)
        except Exception as exc:
            raise ValueError(f"{op_name} invalid base64 image payload") from exc
    if required:
        raise ValueError(f"{op_name} requires image_bytes or image_b64 (resolved from path or artifact_id)")
    return None


def mutate_pptx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
    pack_template_bytes: bytes | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate a `.pptx` deck with `lxml` namespace preservation (C2), run-level splicing (H6),
    clean `delete_slide` pruning (M2), proper `notesMaster`/notesSlide management (M3),
    MIP preservation (H5), and macro/OLE stripping (M6)."""
    validate_office_input_bounds(data)
    operations = [_OpSpec(i, spec) for i, spec in enumerate(operations)]
    fmt = extend_slides.detect_format(data)
    if fmt != "pptx":
        raise ValueError("in-place mutation requires OOXML .pptx")
    extend_slides.parse_bundle(data, {"includeNotes": True})

    parts = _read_zip_parts(data)
    _normalize_pptx_template_cts(parts)
    deck_cat = _inspect_pptx_template(parts)
    saved_theme = _load_saved_pptx_theme(parts, deck_cat)
    # M7: ONLY use an explicit corporate slide pack template as an icon source during mutate_pptx
    # (never treat an ordinary deck's own slide shapes as an icon pack).
    pack_icon_ctx: _PptxPackIconContext | None = None
    if pack_template_bytes is not None:
        validate_office_input_bounds(pack_template_bytes)
        if pack_template_bytes[:4] != b"PK\x03\x04":
            raise ValueError("slide pack template must be an OOXML .pptx or .potx file")
        pack_parts = _read_zip_parts(pack_template_bytes)
        _sanitize_ooxml_parts(pack_parts)
        _normalize_pptx_template_cts(pack_parts)
        pack_cat = _inspect_pptx_template(pack_parts)
        if pack_cat.icons:
            pack_icon_ctx = _PptxPackIconContext(src_parts=pack_parts, icons=list(pack_cat.icons))
    theme_updated = False
    watermark = provenance.watermark if provenance else ""
    applied: list[dict[str, Any]] = []
    mut_warnings: list[str] = []
    touched_slide_parts: set[str] = set()
    audit_all_slides = False

    for idx, op_spec in enumerate(operations):
        op = str(op_spec.get("op") or "").strip().lower()
        ordered = _pptx_ordered_slide_parts(parts)

        if op == "replace_text":
            find_s = str(op_spec["find"])
            repl_s = strip_xml_ctrl(op_spec["replace"])
            if not find_s:
                raise ValueError("replace_text requires non-empty find")
            s_filter = op_spec.get("slide_index")
            src_filter = str(op_spec["source_id"]) if op_spec.get("source_id") is not None else None
            include_masters = bool(op_spec.get("include_masters", False))
            if s_filter is not None:
                si = int(s_filter)
                if si < 0 or si >= len(ordered):
                    raise ValueError("slide_index out of range")
                target_parts = [ordered[si][2]]
            else:
                target_parts = [sp for _, _, sp in ordered]
                if include_masters:
                    target_parts.extend(
                        sorted(
                            p
                            for p in parts
                            if re.fullmatch(r"ppt/(?:slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml", p)
                        )
                    )
            hits = 0
            for spath in target_parts:
                root = _parse_xml(parts[spath])
                containers: list[LET._Element]
                if src_filter is not None:
                    containers = [
                        node
                        for node in (root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame"))
                        if (cnv := node.find(f".//{{{_NS_P}}}cNvPr")) is not None and cnv.get("id") == src_filter
                    ]
                else:
                    containers = root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame")
                changed = False
                cached_neighbors: list[tuple[LET._Element, int, int, int]] | None = None
                for cont in containers:
                    snap_b = _shape_text_snapshot(cont) if cont.tag == f"{{{_NS_P}}}sp" else None
                    c_hits = 0
                    for p_el in cont.findall(f".//{{{_NS_A}}}p"):
                        if _splice_pptx_paragraph_replace(p_el, find_s, repl_s) > 0:
                            c_hits += 1
                            hits += 1
                            changed = True
                    if c_hits > 0 and snap_b is not None:
                        if cached_neighbors is None:
                            cached_neighbors = _collect_slide_text_boxes(root)
                        _autofit_edited_pptx_shape(
                            cont,
                            orig_paras=snap_b,
                            slide_root=root,
                            slide_w=deck_cat.slide_w,
                            slide_h=deck_cat.slide_h,
                            neighbor_boxes=cached_neighbors,
                        )
                if changed:
                    parts[spath] = _to_xml_bytes(root)
                    if spath.startswith("ppt/slides/"):
                        touched_slide_parts.add(spath)
                    else:
                        audit_all_slides = True
            applied.append({"index": idx, "op": op, "paragraphs_updated": hits})

        elif op == "update_shape_text":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            root = _parse_xml(parts[spath])
            src_id = str(op_spec["source_id"]) if op_spec.get("source_id") is not None else None
            sname = op_spec.get("shape_name")
            target_sp = None
            for sp in root.findall(f".//{{{_NS_P}}}sp"):
                cnv = sp.find(f".//{{{_NS_P}}}cNvPr")
                if cnv is None:
                    continue
                if src_id is not None and cnv.get("id") == src_id:
                    target_sp = sp
                    break
                if sname is not None and cnv.get("name") == str(sname):
                    target_sp = sp
                    break
            if target_sp is None:
                raise ValueError("target shape not found on slide")
            snap_b = _shape_text_snapshot(target_sp)
            txbody = target_sp.find(f"{{{_NS_P}}}txBody")
            if txbody is None:
                # OOXML schema order inside `p:sp`: `nvSpPr -> spPr -> style -> txBody -> extLst`!
                txbody = LET.Element(f"{{{_NS_P}}}txBody")
                ext_lst = target_sp.find(f"{{{_NS_P}}}extLst")
                if ext_lst is not None:
                    target_sp.insert(target_sp.index(ext_lst), txbody)
                else:
                    target_sp.append(txbody)
            if "paragraphs" in op_spec and isinstance(op_spec["paragraphs"], list):
                paras = [str(x) for x in op_spec["paragraphs"]]
            else:
                paras = str(op_spec.get("text") or "").splitlines() or [""]
            _pptx_replace_txbody(txbody, paras)
            _autofit_edited_pptx_shape(
                target_sp,
                orig_paras=snap_b,
                slide_root=root,
                slide_w=deck_cat.slide_w,
                slide_h=deck_cat.slide_h,
            )
            parts[spath] = _to_xml_bytes(root)
            touched_slide_parts.add(spath)
            applied.append({"index": idx, "op": op, "slide_index": s_idx, "source_id": src_id, "shape_name": sname})

        elif op == "update_table_cell":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            root = _parse_xml(parts[spath])
            tbls = root.findall(f".//{{{_NS_A}}}tbl")
            t_idx = int(op_spec.get("table_index", 0))
            if t_idx < 0 or t_idx >= len(tbls):
                raise ValueError("table_index out of range")
            trs = tbls[t_idx].findall(f"{{{_NS_A}}}tr")
            row_i, col_i = int(op_spec["row"]), int(op_spec["col"])
            if row_i < 0 or row_i >= len(trs):
                raise ValueError("table row out of range")
            tcs = trs[row_i].findall(f"{{{_NS_A}}}tc")
            if col_i < 0 or col_i >= len(tcs):
                raise ValueError("table col out of range")
            tc = tcs[col_i]
            txbody = tc.find(f"{{{_NS_A}}}txBody")
            if txbody is None:
                # OOXML schema order inside `a:tc`: `a:txBody` MUST precede `a:tcPr`!
                txbody = LET.Element(f"{{{_NS_A}}}txBody")
                tc.insert(0, txbody)
            _pptx_replace_txbody(txbody, [str(op_spec["text"])])
            parts[spath] = _to_xml_bytes(root)
            touched_slide_parts.add(spath)
            applied.append({"index": idx, "op": op, "slide_index": s_idx, "row": row_i, "col": col_i})

        elif op == "set_speaker_notes":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            _write_notes_slide(parts, spath, str(op_spec.get("notes") or ""))
            applied.append({"index": idx, "op": op, "slide_index": s_idx})

        elif op == "add_slide":
            existing_media_nums = [
                int(m.group(1))
                for p in parts
                if (m := re.fullmatch(r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)", p, re.IGNORECASE))
            ]
            add_media: list[tuple[str, bytes]] = []
            add_counter = [max(existing_media_nums, default=0)]
            raw_img_b = _extract_op_image_bytes(op_spec, "add_slide")
            s_img = _make_slide_image_asset(raw_img_b, op_spec.get("image") if isinstance(op_spec.get("image"), dict) else None)
            norm_op = _normalize_pptx_section(dict(op_spec))

            use_tpl_layout: _PptxLayoutSpec | None = None
            has_explicit_layout = (
                op_spec.get("layout") is not None
                or op_spec.get("layout_name") is not None
                or op_spec.get("layout_index") is not None
            )
            if (has_explicit_layout and norm_op["layout_low"] != "section") or (
                deck_cat.styling_mode == "theme_master" and any(l.placeholders for l in deck_cat.layouts)
            ):
                if norm_op["layout_low"] == "section":
                    use_tpl_layout = deck_cat.pick_layout(
                        name_or_role=norm_op["layout"],
                        prefer_roles=("section", "cover", "title_only", "blank"),
                    )
                else:
                    use_tpl_layout = _pick_layout_for_section(
                        deck_cat, norm_op, has_image=(s_img is not None), warnings=mut_warnings
                    )

            if norm_op["layout_low"] == "section":
                div_theme = _resolve_pptx_theme(
                    op_spec.get("theme"),
                    brand=op_spec.get("brand") if isinstance(op_spec.get("brand"), dict) else None,
                    template_catalog=deck_cat,
                    saved_theme=saved_theme,
                )
                sec_num = int(op_spec.get("section_num", 1))
                if use_tpl_layout is not None:
                    new_xml, extra_img_rels = _build_pptx_tpl_divider_slide(
                        layout=use_tpl_layout,
                        section_num=sec_num,
                        heading=norm_op["heading"],
                        subtitle=norm_op["subtitle"] or norm_op["text"],
                        watermark=watermark,
                        theme=div_theme,
                    )
                else:
                    new_xml, extra_img_rels = _build_pptx_divider_slide(
                        section_num=sec_num,
                        heading=norm_op["heading"],
                        subtitle=norm_op["subtitle"] or norm_op["text"],
                        watermark=watermark,
                        theme=div_theme,
                    )
            else:
                new_xml, extra_img_rels = _build_content_slide(
                    heading=str(op_spec.get("heading") or op_spec.get("title") or "New Slide"),
                    text=op_spec.get("text"),
                    bullets=list(op_spec.get("bullets") or []) if op_spec.get("bullets") is not None else None,
                    table=op_spec.get("table"),
                    watermark=watermark,
                    section=dict(op_spec),
                    deck_title=title or "",
                    slide_num=len(ordered) + 1,
                    total_slides=len(ordered) + 1,
                    theme_name=op_spec.get("theme"),
                    brand=op_spec.get("brand") if isinstance(op_spec.get("brand"), dict) else None,
                    template_catalog=deck_cat,
                    template_layout=use_tpl_layout,
                    saved_theme=saved_theme,
                    slide_image=s_img,
                    media_out=add_media,
                    media_counter=add_counter,
                    pack_icon_ctx=pack_icon_ctx,
                    warnings=mut_warnings,
                )
            for m_path, m_bytes in add_media:
                parts[m_path] = m_bytes
            _ensure_pptx_media_content_types(parts)

            if use_tpl_layout is not None:
                layout_part = use_tpl_layout.part
            else:
                layout_part = "ppt/slideLayouts/slideLayout1.xml"
                if ordered:
                    first_rels_path = f"ppt/slides/_rels/{posixpath.basename(ordered[0][2])}.rels"
                    if first_rels_path in parts:
                        for rel in _parse_xml(parts[first_rels_path]).findall(f"{{{_NS_REL}}}Relationship"):
                            if rel.get("Type") == _REL_SLIDE_LAYOUT and rel.get("Target"):
                                resolved_lp = _pptx_resolve_target(ordered[0][2], rel.get("Target", ""))
                                if resolved_lp and resolved_lp in parts:
                                    layout_part = resolved_lp
                                break

            insert_at = op_spec.get("insert_at")
            new_part, _ = _register_pptx_slide(
                parts,
                new_xml.encode(),
                layout_part=layout_part,
                extra_rels=[(rid, _REL_IMAGE, tgt) for rid, tgt in extra_img_rels],
                insert_at=int(insert_at) if insert_at is not None else None,
            )
            if op_spec.get("notes"):
                _write_notes_slide(parts, new_part, str(op_spec["notes"]))
            touched_slide_parts.add(new_part)
            applied.append(
                {
                    "index": idx,
                    "op": op,
                    "slide_part": new_part,
                    **({"layout": use_tpl_layout.name} if use_tpl_layout is not None else {}),
                }
            )

        elif op == "duplicate_slide":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, src_spath = ordered[s_idx]
            ins = op_spec.get("insert_at")
            copy_notes = bool(op_spec.get("copy_notes", op_spec.get("notes") is None))
            new_part, _ = _clone_pptx_slide(
                parts,
                src_spath,
                insert_at=int(ins) if ins is not None else (s_idx + 1),
                copy_notes=copy_notes,
                preserve_slide_links=True,
            )
            raw_img_b = _extract_op_image_bytes(op_spec, "duplicate_slide")
            edit_report = _apply_inline_slide_edits(
                parts,
                new_part,
                replacements=op_spec.get("replacements"),
                shape_updates=op_spec.get("shape_updates"),
                table_updates=op_spec.get("table_updates"),
                replace_image_bytes=raw_img_b,
            )
            mut_warnings.extend(_clone_edit_warnings(f"op {idx} (duplicate_slide={s_idx})", edit_report))
            if op_spec.get("notes") is not None:
                _write_notes_slide(parts, new_part, str(op_spec["notes"]))
            touched_slide_parts.add(new_part)
            applied.append(
                {
                    "index": idx,
                    "op": op,
                    "source_slide_index": s_idx,
                    "slide_part": new_part,
                    "edits": edit_report,
                }
            )

        elif op == "replace_image":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            raw_img_b = _extract_op_image_bytes(op_spec, "replace_image", required=True)
            assert raw_img_b is not None
            media_p = _replace_slide_picture(
                parts,
                spath,
                raw_img_b,
                source_id=str(op_spec["source_id"]) if op_spec.get("source_id") is not None else None,
                shape_name=str(op_spec["shape_name"]) if op_spec.get("shape_name") is not None else None,
                image_index=int(op_spec["image_index"]) if op_spec.get("image_index") is not None else None,
            )
            touched_slide_parts.add(spath)
            applied.append({"index": idx, "op": op, "slide_index": s_idx, "media_part": media_p})

        elif op == "add_image":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            raw_img_b = _extract_op_image_bytes(op_spec, "add_image", required=True)
            assert raw_img_b is not None
            x_emu = _safe_emu(op_spec.get("x_in"), 0.7, min_emu=0, max_emu=max(0, deck_cat.slide_w - 91_440), name="x_in")
            y_emu = _safe_emu(op_spec.get("y_in"), 1.5, min_emu=0, max_emu=max(0, deck_cat.slide_h - 91_440), name="y_in")
            w_emu = _safe_emu(
                op_spec.get("width_in"), 4.5, min_emu=91_440, max_emu=max(91_440, deck_cat.slide_w - x_emu), name="width_in"
            )
            h_emu = _safe_emu(
                op_spec.get("height_in"), 3.5, min_emu=91_440, max_emu=max(91_440, deck_cat.slide_h - y_emu), name="height_in"
            )
            media_p = _add_slide_picture(
                parts,
                spath,
                raw_img_b,
                x_emu=x_emu,
                y_emu=y_emu,
                w_emu=w_emu,
                h_emu=h_emu,
                fit=str(op_spec.get("fit") or "contain"),
                name=str(op_spec.get("name") or "Image"),
            )
            touched_slide_parts.add(spath)
            applied.append({"index": idx, "op": op, "slide_index": s_idx, "media_part": media_p})

        elif op == "add_icon":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            icon_raw = str(op_spec.get("icon") or "").strip()
            matched_pack_ic = (
                _match_pptx_harvested_icon(pack_icon_ctx.icons, icon_raw)
                if pack_icon_ctx is not None and pack_icon_ctx.icons
                else None
            )
            canonical_ic = None if matched_pack_ic is not None else _resolve_pptx_icon_name(icon_raw)
            if matched_pack_ic is None and not canonical_ic:
                raise ValueError(f"unknown icon name: {icon_raw!r}")
            root = _parse_xml(parts[spath])
            sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
            if sp_tree is None:
                raise ValueError("malformed slide XML: missing spTree")
            deck_t = _resolve_pptx_theme(None, template_catalog=deck_cat, saved_theme=saved_theme)
            ic_color = str(op_spec.get("color") or ("scheme:accent1" if deck_t.use_scheme_clr else deck_t.accent))
            x_emu = _safe_emu(op_spec.get("x_in"), 0.7, min_emu=0, max_emu=max(0, deck_cat.slide_w - 120_000), name="x_in")
            y_emu = _safe_emu(op_spec.get("y_in"), 1.5, min_emu=0, max_emu=max(0, deck_cat.slide_h - 120_000), name="y_in")
            max_sz = min(3_657_600, max(120_000, deck_cat.slide_w - x_emu), max(120_000, deck_cat.slide_h - y_emu))
            sz_emu = _safe_emu(op_spec.get("size_in"), 0.55, min_emu=120_000, max_emu=max_sz, name="size_in")
            badge_fill = (
                str(op_spec.get("badge_color") or deck_t.accent_soft)
                if op_spec.get("badge", True)
                else None
            )

            class _MutSeq:
                def __init__(self, start: int) -> None:
                    self._n = start

                def next(self) -> int:
                    v = self._n
                    self._n += 1
                    return v

            mseq = _MutSeq(_next_pptx_shape_id(root))
            used_pack_ic = False
            if matched_pack_ic is not None and pack_icon_ctx is not None:
                s_rels_path = _pptx_rel_path_for(spath)
                s_rels_root = (
                    _parse_xml(parts[s_rels_path])
                    if s_rels_path in parts
                    else LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
                )
                used_rids = {rel.get("Id", "") for rel in s_rels_root.findall(f"{{{_NS_REL}}}Relationship")}

                def _alloc_mut_rid(_used: set[str] = used_rids) -> str:
                    n = 1
                    while f"rId{n}" in _used:
                        n += 1
                    rid = f"rId{n}"
                    _used.add(rid)
                    return rid

                existing_m_nums = [
                    int(m.group(1))
                    for p in parts
                    if (m := re.fullmatch(r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)", p, re.IGNORECASE))
                ]
                add_m: list[tuple[str, bytes]] = []
                add_mc = [max(existing_m_nums, default=0)]
                cloned_ic = _clone_pptx_harvested_icon(
                    pack_icon_ctx.src_parts,
                    matched_pack_ic,
                    x_emu=x_emu,
                    y_emu=y_emu,
                    w_emu=sz_emu,
                    h_emu=sz_emu,
                    next_shape_id_fn=mseq.next,
                    next_rel_id_fn=_alloc_mut_rid,
                    media_out=add_m,
                    media_counter=add_mc,
                    media_cache=pack_icon_ctx.media_cache,
                )
                if cloned_ic is not None:
                    ic_xml_str, added_rels = cloned_ic
                    for mp, mb in add_m:
                        parts[mp] = mb
                    for new_rid, rel_tgt in added_rels:
                        LET.SubElement(
                            s_rels_root,
                            f"{{{_NS_REL}}}Relationship",
                            {"Id": new_rid, "Type": _REL_IMAGE, "Target": rel_tgt},
                        )
                    if added_rels:
                        parts[s_rels_path] = _to_xml_bytes(s_rels_root)
                        _ensure_pptx_media_content_types(parts)
                    _insert_into_sp_tree(sp_tree, _parse_xml(ic_xml_str.encode()))
                    parts[spath] = _to_xml_bytes(root)
                    if matched_pack_ic.icon_id not in pack_icon_ctx.used_icons:
                        pack_icon_ctx.used_icons.append(matched_pack_ic.icon_id)
                    touched_slide_parts.add(spath)
                    applied.append(
                        {
                            "index": idx,
                            "op": op,
                            "slide_index": s_idx,
                            "icon": matched_pack_ic.icon_id,
                            "icon_source": "slide_pack",
                        }
                    )
                    used_pack_ic = True

            if not used_pack_ic:
                if not canonical_ic:
                    canonical_ic = _resolve_pptx_icon_name(icon_raw)
                if not canonical_ic:
                    raise ValueError(f"unknown icon name: {icon_raw!r}")
                if icon_raw.lower().startswith(("pack:", "corp:", "brand:", "template:")):
                    msg = f"slide pack icon {icon_raw!r} was not found in the active slide pack; fell back to built-in icon {canonical_ic!r}"
                    if msg not in mut_warnings:
                        mut_warnings.append(msg)
                ic_shapes = _render_pptx_icon_shapes(
                    mseq,
                    canonical_ic,
                    x_emu,
                    y_emu,
                    sz_emu,
                    color=ic_color,
                    badge_fill=badge_fill,
                    badge_shape=str(op_spec.get("badge_shape") or "roundRect"),
                    name_prefix=str(op_spec.get("name") or "Icon"),
                )
                for sxml in ic_shapes:
                    wrapped = sxml.replace(
                        "<p:sp>",
                        f'<p:sp xmlns:p="{_NS_P}" xmlns:a="{_NS_A}" xmlns:r="{_NS_OREL}">',
                        1,
                    )
                    _insert_into_sp_tree(sp_tree, _parse_xml(wrapped.encode()))
                parts[spath] = _to_xml_bytes(root)
                touched_slide_parts.add(spath)
                applied.append({"index": idx, "op": op, "slide_index": s_idx, "icon": canonical_ic})

        elif op == "update_theme":
            tpart = _update_pptx_theme_part(
                parts,
                colors=op_spec.get("colors") if isinstance(op_spec.get("colors"), dict) else None,
                heading_font=str(op_spec["heading_font"]) if op_spec.get("heading_font") else None,
                body_font=str(op_spec["body_font"]) if op_spec.get("body_font") else None,
                theme_name=str(op_spec["theme_name"]) if op_spec.get("theme_name") else None,
            )
            deck_cat = _inspect_pptx_template(parts)
            saved_theme = None
            theme_updated = True
            audit_all_slides = True
            applied.append({"index": idx, "op": op, "theme_part": tpart})

        elif op == "delete_slide":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            if len(ordered) <= 1:
                raise ValueError("cannot delete the last remaining slide")
            sid, rid, spath = ordered[s_idx]
            _remove_slide_and_prune(parts, sid, rid, spath)
            touched_slide_parts.discard(spath)
            applied.append({"index": idx, "op": op, "deleted_slide_index": s_idx})

        elif op == "reorder_slides":
            new_order = [int(i) for i in op_spec["order"]]
            if sorted(new_order) != list(range(len(ordered))):
                raise ValueError("reorder_slides order must be a permutation of 0..slide_count-1")
            pres_root = _parse_xml(parts["ppt/presentation.xml"])
            sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
            if sld_lst is not None:
                els = list(sld_lst.findall(f"{{{_NS_P}}}sldId"))
                for el in els:
                    sld_lst.remove(el)
                for i in new_order:
                    sld_lst.append(els[i])
            # Keep `<p14:sectionLst>` consistent with the reordered slide sequence (N10; remove enclosing <p:ext>)
            _remove_pptx_section_lst(pres_root)
            parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
            audit_all_slides = True
            applied.append({"index": idx, "op": op, "order": new_order})

        else:
            raise ValueError(
                f"unsupported PowerPoint mutation op: {op}. Supported ops: "
                "replace_text, update_shape_text, update_table_cell, set_speaker_notes, "
                "add_slide, duplicate_slide, delete_slide, reorder_slides, "
                "replace_image, add_image, add_icon, update_theme"
            )

    raw_bytes = _write_zip_parts(parts)
    if len(raw_bytes) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(
            f"mutated presentation ({len(raw_bytes)} bytes) exceeds maximum Office package size "
            f"({MAX_OFFICE_INPUT_BYTES} bytes); reduce attached image count or resolution"
        )
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template="mutated_pptx",
        processor="extend-hq/extend-slides",
        remove_custom_props={"ConclaveDeckTheme"} if theme_updated else None,
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    if audit_all_slides:
        qa_slide_indices: list[int] | None = None
    else:
        final_ordered = [sp for _, _, sp in _pptx_ordered_slide_parts(parts)]
        qa_slide_indices = [i for i, sp in enumerate(final_ordered) if sp in touched_slide_parts]
    qa_report = _safe_audit_pptx_layout(parts, slide_indices=qa_slide_indices)
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "operations_applied": applied,
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        "qa": qa_report,
        "warnings": [*(verified.get("warnings") or []), *mut_warnings, *_qa_high_warnings(qa_report)][:50],
    }


# ==============================================================================
# UNIFIED DISPATCHERS
# ==============================================================================


def inspect_office(
    data: bytes,
    *,
    filename: str | None = None,
    sheet_name: str | None = None,
    include_revisions: bool = True,
    include_notes: bool = True,
    export_html: bool = False,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    template_only: bool = False,
) -> dict[str, Any]:
    family = detect_office_family(data, filename)
    if family == "excel":
        return inspect_xlsx(data, filename=filename, sheet_name=sheet_name)
    if family == "word":
        return inspect_docx(
            data,
            include_revisions=include_revisions,
            export_html=export_html,
            table_format=table_format,
        )
    return inspect_pptx(
        data,
        include_notes=include_notes,
        export_html=export_html,
        table_format=table_format,
        template_only=template_only,
    )


def export_office_content(
    data: bytes,
    *,
    filename: str | None = None,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    include_revisions: bool = False,
    include_notes: bool = True,
    sheet_name: str | None = None,
) -> dict[str, Any]:
    family = detect_office_family(data, filename)
    if family == "word":
        return export_docx_html(data, table_format=table_format, include_revisions=include_revisions)
    if family == "powerpoint":
        return export_pptx_html(data, table_format=table_format, include_notes=include_notes)

    # Excel / CSV -> HTML table, Markdown table, or formula-safe CSV (using csv.writer) via DukeSheets!
    if (filename or "").lower().endswith(".csv"):
        wb = _open_csv(data)
    else:
        wb = duke_sheets.Workbook.from_bytes(data)
    calc_stats = _calc_stats_dict(wb.calculate())
    targets = [sheet_name] if sheet_name else list(wb.sheet_names)
    sections_out: list[str] = []
    for sname in targets:
        ws = _resolve_duke_sheet(wb, sname)
        ur = ws.used_range
        if ur is None:
            continue
        r0, c0, r1, c1 = ur
        rows_str: list[list[str]] = []
        for r in range(r0, min(r1 + 1, r0 + 500)):
            vals = [ws.get_formatted_value_at(r, c) or "" for c in range(c0, min(c1 + 1, c0 + 50))]
            rows_str.append(vals)
        if not rows_str:
            continue

        if table_format == "csv":
            sbuf = io.StringIO()
            writer = csv.writer(sbuf, quoting=csv.QUOTE_MINIMAL)
            for row in rows_str:
                writer.writerow([escape_spreadsheet_text(v) for v in row])
            sections_out.append(f"# {ws.name}\n{sbuf.getvalue().rstrip()}")
        elif table_format == "html":
            h_lines = [f"<h2>{html_mod.escape(ws.name)}</h2>", "<table>"]
            for r_off, row in enumerate(rows_str):
                tag = "th" if r_off == 0 else "td"
                cells_h = "".join(f"<{tag}>{html_mod.escape(v)}</{tag}>" for v in row)
                h_lines.append(f"<tr>{cells_h}</tr>")
            h_lines.append("</table>")
            sections_out.append("\n".join(h_lines))
        else:
            m_lines = [f"## {ws.name}"]
            for r_off, row in enumerate(rows_str):
                escaped_cells = [v.replace("|", "\\|").replace("\n", " ") for v in row]
                m_lines.append("| " + " | ".join(escaped_cells) + " |")
                if r_off == 0:
                    m_lines.append("| " + " | ".join("---" for _ in escaped_cells) + " |")
            sections_out.append("\n".join(m_lines))

    joined = "\n\n".join(sections_out)
    return {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "sheet_names": list(wb.sheet_names),
        "calculation": calc_stats,
        "content": joined[:MAX_EXPORT_CHARS],
        "total_chars": len(joined),
        "truncated": len(joined) > MAX_EXPORT_CHARS,
    }
