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

import csv
import html as html_mod
import io
import json
import os
import posixpath
import re
import tempfile
import zipfile
from dataclasses import dataclass, field
from typing import Any, Literal

import duke_sheets
import extend_pages
import extend_slides
from lxml import etree as LET

from .pptx_builder import SLIDE_H as _PPTX_SLIDE_H
from .pptx_builder import SLIDE_W as _PPTX_SLIDE_W
from .pptx_builder import _normalize_section as _normalize_pptx_section
from .pptx_builder import build_cover_slide as _build_pptx_cover_slide
from .pptx_builder import build_modern_content_slide as _build_pptx_modern_slide
from .pptx_builder import build_provenance_appendix_slide as _build_pptx_prov_slide
from .pptx_builder import build_section_divider_slide as _build_pptx_divider_slide
from .pptx_builder import resolve_theme as _resolve_pptx_theme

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

_XLFN_SAFE_FUNCTIONS = frozenset(
    {
        "IFS",
        "IFNA",
        "XLOOKUP",
        "MAXIFS",
        "MINIFS",
        "SWITCH",
        "TEXTJOIN",
        "CONCAT",
        "STDEV.S",
        "STDEV.P",
        "VAR.S",
        "VAR.P",
        "PERCENTILE.INC",
        "PERCENTILE.EXC",
        "RANK.EQ",
    }
)

_SAFE_EXCEL_FUNCTION_NAMES = (
    frozenset(
        {
            "SUM",
            "SUMIF",
            "SUMIFS",
            "SUMPRODUCT",
            "SUMSQ",
            "AVERAGE",
            "AVERAGEIF",
            "AVERAGEIFS",
            "MIN",
            "MAX",
            "COUNT",
            "COUNTA",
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
            "PI",
            "POWER",
            "SQRT",
            "LN",
            "LOG",
            "LOG10",
            "EXP",
            "PRODUCT",
            "IF",
            "IFERROR",
            "AND",
            "OR",
            "NOT",
            "NPV",
            "IRR",
            "XIRR",
            "XNPV",
            "PMT",
            "PV",
            "FV",
            "RATE",
            "NPER",
            "SLN",
            "DB",
            "DDB",
            "EFFECT",
            "NOMINAL",
            "MEDIAN",
            "STDEV",
            "STDEVP",
            "VAR",
            "PERCENTILE",
            "RANK",
            "LARGE",
            "SMALL",
            "VLOOKUP",
            "HLOOKUP",
            "INDEX",
            "MATCH",
            "CHOOSE",
            "ISBLANK",
            "ISNUMBER",
            "ISERROR",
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
            "REPT",
            "CONCATENATE",
            "TEXT",
            "VALUE",
            "DATE",
            "TODAY",
            "YEAR",
            "MONTH",
            "DAY",
            "EOMONTH",
            "EDATE",
            "DATEDIF",
            "NETWORKDAYS",
            "WORKDAY",
        }
    )
    | _XLFN_SAFE_FUNCTIONS
)

_CELL_REF_RE = re.compile(r"^\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}$", re.IGNORECASE)
_COL_ONLY_RE = re.compile(r"^\$?[A-Z]{1,3}$", re.IGNORECASE)
_ROW_ONLY_RE = re.compile(r"^\$[1-9][0-9]{0,6}$")
_NUM_RE = re.compile(r"^(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?")
_UNQUOTED_IDENT_RE = re.compile(r"^[A-Za-z_\\$][A-Za-z0-9_.\\$]*")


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


def _tokenize_excel_formula(body: str) -> list[tuple[str, str]] | None:
    """Lex an Excel formula body (without leading `=`) into typed tokens. Returns None on illegal syntax."""
    tokens: list[tuple[str, str]] = []
    i = 0
    n = len(body)
    while i < n:
        ch = body[i]
        if ch.isspace():
            i += 1
            continue
        # Pipe / external workbook brackets are NEVER allowed (blocks DDE `=CMD|...` and `[evil.xlsx]`).
        if ch in ("|", "[", "]"):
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
        # Quoted sheet reference: `'Sheet Name'!A1` (reject `[` or `]` inside quoted sheet name!).
        if ch == "'":
            j = i + 1
            while j < n:
                if body[j] == "'":
                    if j + 1 < n and body[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            if j >= n or body[j] != "'" or j + 1 >= n or body[j + 1] != "!":
                return None
            sheet_raw = body[i + 1 : j].replace("''", "'")
            if not sheet_raw or _INVALID_SHEET_CHARS_RE.search(sheet_raw):
                return None
            tokens.append(("SHEET", body[i : j + 2]))
            i = j + 2
            continue
        # Postfix percent operator (`50%`, `A1%`, `(A1+B1)%`)
        if ch == "%":
            tokens.append(("PERCENT", "%"))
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
        # Numbers (including `.5`, `1e-5`).
        if ch.isdigit() or (ch == "." and i + 1 < n and body[i + 1].isdigit()):
            m = _NUM_RE.match(body[i:])
            if not m:
                return None
            tokens.append(("NUMBER", m.group(0)))
            i += len(m.group(0))
            continue
        # Identifiers, cell references, `$1` row refs, function names, or unquoted sheet references (`Sheet1!`).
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
            if k < n and body[k] == "(" and ident.upper() in _XLFN_SAFE_FUNCTIONS:
                out.append(f"_xlfn.{ident.upper()}")
            else:
                out.append(ident)
            i = end
            continue
        out.append(ch)
        i += 1
    return "".join(out)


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
    `DDE`, `RTD`, `_xll.*`) and external workbook links (`[...]`), while permitting valid financial formulas,
    allow-listed `_xlfn.*` future functions (`_xlfn.XLOOKUP`, `_xlfn.IFNA`, `_xlfn.IFS`), string literals,
    quoted sheet names, `$1:$1` row ranges, `A1%`, and multi-area defined names (C1, H3, H5, N1, N8).
    """
    if not expr or len(expr) > 2_000:
        return False
    if require_leading_equals:
        if not expr.startswith("="):
            return False
        body = expr[1:].strip()
    else:
        body = expr[1:].strip() if expr.startswith("=") else expr.strip()
    if not body:
        return False

    tokens = _tokenize_excel_formula(body)
    if not tokens:
        return False

    allowed_lower = {nm.lower() for nm in (allowed_names or ())}
    depth = 0
    # Track whether the previous token completed an operand value (forbids adjacent `REF REF`, e.g. `AB1 CD2`).
    expect_operand = True
    idx = 0
    total = len(tokens)
    while idx < total:
        kind, val = tokens[idx]
        if kind == "FUNC":
            if not expect_operand:
                return False
            if val.startswith("_XLFN."):
                if val[6:] not in _XLFN_SAFE_FUNCTIONS:
                    return False
            elif val not in _SAFE_EXCEL_FUNCTION_NAMES:
                return False
            if idx + 1 >= total or tokens[idx + 1][0] != "LPAREN":
                return False
            depth += 1
            expect_operand = True
            idx += 2
            continue
        if kind == "LPAREN":
            if not expect_operand:
                return False
            depth += 1
            expect_operand = True
            idx += 1
            continue
        if kind == "RPAREN":
            if depth <= 0:
                return False
            if expect_operand and not (idx >= 2 and tokens[idx - 1][0] == "LPAREN" and tokens[idx - 2][0] == "FUNC"):
                return False
            depth -= 1
            expect_operand = False
            idx += 1
            continue
        if kind == "PERCENT":
            if expect_operand:
                return False
            idx += 1
            continue
        if kind == "SHEET":
            if not expect_operand:
                return False
            if idx + 1 >= total or tokens[idx + 1][0] not in ("REF", "COL", "ROW", "NUMBER"):
                return False
            idx += 1
            continue
        if kind in ("COL", "ROW"):
            prev_colon = idx > 0 and tokens[idx - 1][0] == "COLON"
            next_colon = idx + 1 < total and tokens[idx + 1][0] == "COLON"
            if not expect_operand or not (prev_colon or next_colon):
                return False
            expect_operand = False
            idx += 1
            continue
        if kind == "IDENT":
            if not expect_operand:
                return False
            if val.lower() not in allowed_lower:
                return False
            expect_operand = False
            idx += 1
            continue
        if kind in ("REF", "NUMBER", "STRING", "BOOL"):
            if not expect_operand:
                return False
            expect_operand = False
            idx += 1
            continue
        if kind == "COLON":
            if expect_operand or idx == 0 or tokens[idx - 1][0] not in ("REF", "COL", "ROW", "NUMBER"):
                return False
            expect_operand = True
            idx += 1
            continue
        if kind == "COMMA":
            if (depth <= 0 and not allow_multi_area) or expect_operand:
                return False
            expect_operand = True
            idx += 1
            continue
        if kind == "OP":
            if expect_operand:
                if val not in ("+", "-"):
                    return False
                idx += 1
                continue
            expect_operand = True
            idx += 1
            continue
        return False

    return depth == 0 and not expect_operand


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


def validate_office_input_bounds(data: bytes) -> None:
    """Enforce strict byte-size and ZIP archive bounds BEFORE passing untrusted bytes to any parser (H1, M8, N3)."""
    if not data:
        raise ValueError("empty Office file")
    if len(data) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
    is_zip = data[:4] == b"PK\x03\x04" or zipfile.is_zipfile(io.BytesIO(data))
    if not is_zip:
        return
    if data[:4] != b"PK\x03\x04":
        raise ValueError("corrupt or unreadable OOXML archive")
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ARCHIVE_ENTRIES:
                raise ValueError("Office archive exceeds maximum entry count")
            total = 0
            for info in infos:
                norm = posixpath.normpath(info.filename)
                if info.filename.startswith("/") or norm == ".." or norm.startswith("../"):
                    raise ValueError("Office archive contains unsafe path")
                if info.file_size > MAX_ARCHIVE_ENTRY_BYTES:
                    raise ValueError("Office archive entry exceeds size limit")
                if (
                    info.file_size > 1_000_000
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > MAX_ARCHIVE_RATIO
                ):
                    raise ValueError("Office archive exceeds compression ratio limit")
                total += info.file_size
                if total > MAX_ARCHIVE_TOTAL_BYTES:
                    raise ValueError("Office archive exceeds total decompressed size limit")
    except zipfile.BadZipFile as exc:
        raise ValueError("corrupt or unreadable OOXML archive") from exc


def _zip_write(zf: zipfile.ZipFile, name: str, data: str | bytes) -> None:
    info = zipfile.ZipInfo(name, date_time=_FIXED_ZIP_TIME)
    info.compress_type = zipfile.ZIP_DEFLATED
    zf.writestr(info, data.encode() if isinstance(data, str) else data)


def _read_zip_parts(data: bytes) -> dict[str, bytes]:
    validate_office_input_bounds(data)
    parts: dict[str, bytes] = {}
    total = 0
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            for info in zf.infolist():
                raw = zf.read(info.filename)
                if len(raw) > MAX_ARCHIVE_ENTRY_BYTES:
                    raise ValueError("Office archive entry exceeds size limit")
                total += len(raw)
                if total > MAX_ARCHIVE_TOTAL_BYTES:
                    raise ValueError("Office archive exceeds total decompressed size limit")
                parts[info.filename] = raw
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError, OSError) as exc:
        raise ValueError("corrupt or unreadable OOXML archive") from exc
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
) -> bytes:
    """Merge Conclave provenance properties into existing `docProps/custom.xml` WITHOUT deleting MIP/Purview
    `MSIP_Label_*` sensitivity labels or customer metadata (H5)."""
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
    conclave_names = {k for k, _ in conclave_props}

    if existing_bytes:
        try:
            root = _parse_xml(existing_bytes)
        except Exception:  # noqa: BLE001
            root = LET.Element(f"{{{_NS_CUSTOM}}}Properties", nsmap={None: _NS_CUSTOM, "vt": _NS_VT})
    else:
        root = LET.Element(f"{{{_NS_CUSTOM}}}Properties", nsmap={None: _NS_CUSTOM, "vt": _NS_VT})

    # Remove only stale Conclave* entries; preserve MSIP_Label_* and all customer custom properties!
    max_pid = 1
    for prop in list(root):
        pname = prop.get("name")
        if pname in conclave_names:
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


def _extract_file_custom_properties(data: bytes, *, max_items: int | None = None) -> dict[str, str]:
    """Read raw `docProps/custom.xml` from an input file (unverified file metadata, NOT authoritative Conclave state)."""
    if data[:4] != b"PK\x03\x04":
        return {}
    try:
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


def _sanitize_ooxml_parts(parts: dict[str, bytes]) -> list[str]:
    """Strip VBA macros, Excel 4.0 macrosheets/dialogsheets, external connections/queryTables, customUI,
    altChunk (`aFChunk`), ActiveX controls, unsafe OLE/external-template/external-media/non-HTTP-hyperlink
    relationships, dangling r:id elements, and DDE/INCLUDE Word fields across ALL XML parts regardless of
    folder names or Transitional/Strict namespaces (M6, N5, Issue 2, B1, B2)."""
    removed: list[str] = []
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
    def _resolve_rel_target(owner_part: str | None, raw_target: str) -> str | None:
        tgt = raw_target.split("#", 1)[0].strip()
        if not tgt or "://" in tgt or tgt.startswith("mailto:"):
            return None
        if tgt.startswith("/"):
            return posixpath.normpath(tgt.lstrip("/"))
        base = posixpath.dirname(owner_part) if owner_part else ""
        return posixpath.normpath(posixpath.join(base, tgt))

    removed_rids_by_owner: dict[str, set[str]] = {}
    stripped_rel_targets: set[str] = set()
    remaining_rel_targets: set[str] = set()
    for rpath in list(parts.keys()):
        if not rpath.endswith(".rels"):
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
        if owner_part in parts and owner_part.endswith(".xml"):
            cleaned_xml = _strip_dangling_rid_elements(parts[owner_part], bad_rids)
            if cleaned_xml is not None:
                parts[owner_part] = cleaned_xml

    # Neutralize dangerous Word fields across EVERY XML part (regardless of folder name or comments.xml, B1/B2).
    for pname in list(parts.keys()):
        if not pname.endswith(".xml") or pname in ("[Content_Types].xml",) or pname.startswith(("docProps/", "docMetadata/")):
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
            if "word.document.macroenabled" in ct_low:
                ov.set("ContentType", _CT_WORD_MAIN)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif "presentation.macroenabled" in ct_low:
                ov.set("ContentType", _CT_PPTX_MAIN)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif "excel.sheet.macroenabled" in ct_low:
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
) -> bytes:
    """Repackage an OOXML archive deterministically (fixed timestamps, sorted entries, merged Conclave + MIP
    provenance, proper lxml `calcPr` handling, and dangerous macro/OLE stripping)."""
    parts = _read_zip_parts(data)

    # Carry forward Purview/MIP `docMetadata/*`, `docProps/custom.xml`, and `docProps/app.xml` from original (H5).
    orig_custom: bytes | None = parts.get("docProps/custom.xml")
    orig_core: bytes | None = parts.get("docProps/core.xml")
    if preserve_from_original and preserve_from_original[:4] == b"PK\x03\x04":
        orig_parts = _read_zip_parts(preserve_from_original)
        if orig_custom is None and "docProps/custom.xml" in orig_parts:
            orig_custom = orig_parts["docProps/custom.xml"]
        if orig_core is None and "docProps/core.xml" in orig_parts:
            orig_core = orig_parts["docProps/core.xml"]
        if "docProps/app.xml" not in parts and "docProps/app.xml" in orig_parts:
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
                    or "extended-properties" in rtype.lower()
                ) and tgt in parts:
                    parts["_rels/.rels"], _ = _ensure_relationship(parts["_rels/.rels"], rtype, tgt)

    _sanitize_ooxml_parts(parts)

    if provenance is not None:
        parts["docProps/core.xml"] = _merge_core_props_xml(
            orig_core, title, provenance.watermark, ", ".join(provenance.sources), provenance.generated_at
        )
        parts["docProps/custom.xml"] = _merge_custom_props_xml(
            orig_custom, provenance, template, processor=processor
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
    if ext in (".docx", ".docm", ".doc", ".odt", ".fodt", ".dotx"):
        return "word"
    if ext in (".xlsx", ".xlsm", ".xlsb", ".xls", ".csv", ".xltx"):
        return "excel"
    if ext in (".pptx", ".pptm", ".ppt", ".odp", ".odg", ".potx"):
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
    safe_names: set[str] = set()
    # 1. Audit every defined name first (no bare names allowed inside refers_to; multi-area refs permitted).
    for name, refers_to in _extract_named_range_defs(wb):
        if not is_safe_excel_formula(
            refers_to, allowed_names=None, require_leading_equals=False, allow_multi_area=True
        ):
            violations.append({"kind": "defined_name", "name": name})
        else:
            safe_names.add(name)
    # 2. Audit every formula cell across all sheets.
    for sname in wb.sheet_names:
        ws = wb.get_sheet(sname)
        for fc in ws.formula_cells:
            f_text = fc.formula if str(fc.formula).startswith("=") else f"={fc.formula}"
            if not is_safe_excel_formula(f_text, allowed_names=safe_names, require_leading_equals=True):
                ref = f"{col_letter(fc.col + 1)}{fc.row + 1}"
                violations.append({"kind": "cell_formula", "sheet": sname, "cell": ref})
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


def _audit_xlsx_xml_formulas(parts: dict[str, bytes]) -> list[dict[str, Any]]:
    """Part-name-agnostic & namespace-agnostic XML formula audit across EVERY `*.xml` part in the archive
    (Transitional AND ISO-Strict SpreadsheetML + Excel extensions): audits `<definedName>` (prefix-blocking
    all `Auto_Open*`/`Auto_Close*` triggers), `<f>`, `<cfRule>/<formula>`, `<dataValidation>/<formula1|2>`,
    `<xm:f>`, `<calculatedColumnFormula>`, and `<totalsRowFormula>` (C1, N1, Issue 2, B1)."""
    violations: list[dict[str, Any]] = []
    safe_names: set[str] = set()
    parsed_xml_parts: list[tuple[str, LET._Element]] = []

    for pname, raw in parts.items():
        if not pname.endswith(".xml") or pname == "[Content_Types].xml" or pname.startswith(("docProps/", "docMetadata/")):
            continue
        try:
            root = _parse_xml(raw)
        except Exception:  # noqa: BLE001
            violations.append({"kind": "malformed_xml", "part": pname})
            continue
        parsed_xml_parts.append((pname, root))
        # Pass 1: Audit ALL `<definedName>` elements regardless of part path or namespace!
        for el in root.iter():
            if _local_name(el.tag) == "definedName" and _is_spreadsheet_ns(_ns_uri(el.tag)):
                name = str(el.get("name") or "")
                if name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
                    violations.append({"kind": "auto_macro_defined_name", "name": name, "part": pname})
                    continue
                expr = (el.text or "").strip()
                if not expr:
                    continue
                if not is_safe_excel_formula(
                    expr, allowed_names=None, require_leading_equals=False, allow_multi_area=True
                ):
                    violations.append({"kind": "xml_defined_name", "name": name, "part": pname})
                elif name:
                    safe_names.add(name)

    # Pass 2: Audit ALL SpreadsheetML / Excel-extension formula & DDE/OLE link elements across EVERY XML part!
    for pname, root in parsed_xml_parts:
        for el in root.iter():
            uri = _ns_uri(el.tag)
            if not _is_spreadsheet_ns(uri):
                continue
            loc = _local_name(el.tag)
            if loc in ("ddeLink", "oleLink"):
                violations.append({"kind": f"xml_{loc}", "part": pname})
            elif loc in ("f", "calculatedColumnFormula", "totalsRowFormula"):
                expr = (el.text or "").strip()
                if expr and not is_safe_excel_formula(
                    expr, allowed_names=safe_names, require_leading_equals=False
                ):
                    violations.append({"kind": f"xml_{loc}", "part": pname})
            elif loc == "formula":
                parent = el.getparent()
                if parent is not None and _local_name(parent.tag) == "cfRule":
                    expr = (el.text or "").strip()
                    if expr and not is_safe_excel_formula(
                        expr, allowed_names=safe_names, require_leading_equals=False
                    ):
                        violations.append({"kind": "conditional_formatting_formula", "part": pname})
            elif loc in ("formula1", "formula2"):
                parent = el.getparent()
                if parent is not None and _local_name(parent.tag) == "dataValidation":
                    expr = (el.text or "").strip()
                    if expr and not is_safe_excel_formula(
                        expr, allowed_names=safe_names, require_leading_equals=False
                    ):
                        violations.append({"kind": "data_validation_formula", "part": pname})
    return violations


def verify_office_output_invariants(
    out_bytes: bytes,
    *,
    original_bytes: bytes | None = None,
    fmt: str | None = None,
    expected_provenance: DeliverableProvenance | None = None,
) -> None:
    """Comprehensive pure-XML post-verification run inside `sandbox-mcp` on executor-produced OOXML outputs
    (defense-in-depth for H1/N9/Issue 2/B1/B2):
    - Enforces archive bounds and clean ZIP header (no prefix bytes)
    - Re-runs `_sanitize_ooxml_parts` on a copy and REJECTS if any dangerous part, relationship, macro sheet,
      connection, queryTable, customUI, altChunk, external media/template, unsafe hyperlink, or Word DDE/INCLUDE
      field exists (part-name-agnostic & Transitional/Strict namespace-agnostic)
    - Audits EVERY SpreadsheetML/Excel-extension formula across ALL `*.xml` parts regardless of folder names
    - Verifies `docProps/custom.xml` Conclave provenance matches `expected_provenance`
    - Verifies Purview/MIP `docMetadata/*` and `MSIP_Label_*` properties survived mutation."""
    validate_office_input_bounds(out_bytes)
    if out_bytes[:4] != b"PK\x03\x04":
        raise ValueError("Office output is not a valid OOXML package")
    parts = _read_zip_parts(out_bytes)

    # 1. Zero dangerous parts, relationships, macro sheets, connections, customUI, altChunk, or Word DDE fields!
    removed = _sanitize_ooxml_parts(dict(parts))
    if removed:
        raise ValueError("Office output contains disallowed active content or relationships")

    # 2. Comprehensive part-name- & namespace-agnostic Excel formula audit across ALL XML parts!
    if _audit_xlsx_xml_formulas(parts):
        raise ValueError("workbook contains disallowed formulas")

    # 3. Verify server-issued Conclave provenance properties match expected_provenance!
    if expected_provenance is not None:
        props = _extract_file_custom_properties(out_bytes)
        expected_map = {
            "ConclaveSpaceId": expected_provenance.space_id,
            "ConclaveEpoch": str(expected_provenance.epoch),
            "ConclaveTaskId": expected_provenance.task_id,
            "ConclaveRootTaskId": expected_provenance.root_task_id,
            "ConclaveWatermark": expected_provenance.watermark,
        }
        for k, exp_v in expected_map.items():
            if props.get(k) != exp_v:
                raise ValueError("Office output provenance mismatch")

    # 4. Verify Purview/MIP metadata & MSIP_Label_* properties survived mutation!
    if original_bytes and original_bytes[:4] == b"PK\x03\x04":
        orig_parts = _read_zip_parts(original_bytes)
        for op_name in orig_parts:
            if op_name.startswith("docMetadata/") and op_name not in parts:
                raise ValueError("Office output stripped sensitivity label metadata")
        orig_props = _extract_file_custom_properties(original_bytes)
        out_props = _extract_file_custom_properties(out_bytes)
        for pk, pv in orig_props.items():
            if pk.startswith("MSIP_Label_") and out_props.get(pk) != pv:
                raise ValueError("Office output stripped sensitivity label metadata")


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
        wb = duke_sheets.Workbook.from_csv_string(data.decode("utf-8", errors="replace"))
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
            numeric_cols: set[int] = set()
            for data_row in tbl.get("rows") or []:
                for ci, val in enumerate(data_row, start=1):
                    col_name = str(cols[ci - 1]).lower() if ci - 1 < len(cols) else ""
                    is_pct = any(k in col_name for k in ("%", "pct", "rate", "margin"))
                    ref = f"{col_letter(ci)}{r}"
                    can_formula = ci >= 2
                    wrote_formula = _set_guarded_cell(ws, ref, val, allow_formula=can_formula)
                    if is_number(val) or wrote_formula:
                        numeric_cols.add(ci)
                        ws.set_cell_style(ref, _STYLE_PCT if is_pct else _STYLE_NUM)
                r += 1
            data_end = r - 1
            if tbl.get("total_row", True) and data_end >= data_start:
                ws.set_cell(f"A{r}", "Total")
                ws.set_cell_style(f"A{r}", _STYLE_SUBHEADER)
                for ci in range(2, len(cols) + 1):
                    col_l = col_letter(ci)
                    ref = f"{col_l}{r}"
                    col_name = str(cols[ci - 1]).lower() if ci - 1 < len(cols) else ""
                    if ci in numeric_cols:
                        is_pct = any(k in col_name for k in ("%", "pct", "rate", "margin"))
                        if is_pct:
                            ws.set_formula(ref, f"=AVERAGE({col_l}{data_start}:{col_l}{data_end})")
                            ws.set_cell_style(ref, _STYLE_TOTAL_PCT)
                        else:
                            ws.set_formula(ref, f"=SUM({col_l}{data_start}:{col_l}{data_end})")
                            ws.set_cell_style(ref, _STYLE_TOTAL_NUM)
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
                ws.set_cell_style(f"B{r}", _STYLE_NUM)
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
    # 3. Pop trailing items from the primary list (`blocks` / `slides` / `sheets`) until strictly under budget
    items = out.get(list_key)
    if isinstance(items, list):
        while len(items) > 1 and len(json.dumps(out, default=str)) > max_bytes:
            items.pop()
        if len(items) == 1 and isinstance(items[0], dict):
            for sub_key in ("rows", "blocks"):
                sub = items[0].get(sub_key)
                if isinstance(sub, list):
                    while len(sub) > 1 and len(json.dumps(out, default=str)) > max_bytes:
                        sub.pop()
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
        hit = full.find(find_s)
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

_PPTX_SLIDE_MASTER_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    "<p:cSld><p:spTree>"
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    "</p:spTree></p:cSld>"
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
    'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
    "</p:sldMaster>"
)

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
            existing_notes = posixpath.normpath(posixpath.join("ppt/slides", rel.get("Target", "")))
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
) -> dict[str, Any]:
    """Inspect a PowerPoint (`.pptx`/`.ppt`/`.odp`/`.odg`) deck using Extend-HQ `extend_slides` with strict
    total-output budget (M7)."""
    validate_office_input_bounds(data)
    fmt = extend_slides.detect_format(data)
    bundle = extend_slides.parse_bundle(data, {"includeNotes": include_notes, "includeCharts": include_charts})

    eff_max_slides = min(max_slides, MAX_INSPECT_SLIDES)
    by_slide: dict[int, list[dict[str, Any]]] = {}
    truncated = False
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

    raw_slides = bundle.get("slides") or []
    if len(raw_slides) > eff_max_slides:
        truncated = True
    slides_out: list[dict[str, Any]] = []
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
            if used_chars + b_sz > MAX_INSPECT_JSON_BYTES and (slides_out or slide_blocks):
                truncated = True
                break
            slide_blocks.append(b_item)
            used_chars += b_sz
        if used_chars >= MAX_INSPECT_JSON_BYTES and not slide_blocks and slides_out:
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
    if export_html:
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
    theme_name: str | None = None,
    media_out: list[tuple[str, bytes]] | None = None,
    media_counter: list[int] | None = None,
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
    return _build_pptx_modern_slide(
        section=sec,
        deck_title=deck_title or heading,
        slide_num=slide_num,
        total_slides=total_slides,
        watermark=watermark,
        theme=_resolve_pptx_theme(theme_name),
        media_out=media_out if media_out is not None else [],
        media_counter=media_counter if media_counter is not None else [0],
    )


def create_pptx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    template: str = "ic_memo_pptx",
    theme: str | None = None,
    include_provenance_slide: bool = False,
    kicker: str | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Create a modern 16:9 widescreen OOXML `.pptx` deck with KPI cards, high-DPI charts,
    auto-proportioned native DrawingML tables, speaker notes, and Extend-HQ `extend_slides` verification."""
    deck_theme = _resolve_pptx_theme(theme)
    raw_sections = (
        list(sections)
        if sections is not None
        else (
            []
            if tables
            else [{"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}]
        )
    )
    norm_sections: list[dict[str, Any]] = []
    for i, raw_sec in enumerate(raw_sections):
        norm = _normalize_pptx_section(raw_sec)
        has_any = (
            norm["layout"] == "section"
            or bool(norm["bullets"])
            or bool(norm["text"])
            or bool(norm["metrics"])
            or bool(norm["table"])
            or bool(norm["chart"])
            or bool(norm["columns"])
            or bool(norm["callout"])
        )
        if not has_any:
            raise ValueError(
                f"slide section {i + 1} ('{norm['heading']}') has no content; provide at least one of: "
                "bullets, text, metrics, table, chart, columns, callout, or layout='section'"
            )
        norm_sections.append(norm)

    extra_tables = list(tables or [])
    total_slides = 1 + len(norm_sections) + len(extra_tables) + (1 if include_provenance_slide else 0)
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

    media_parts: list[tuple[str, bytes]] = []
    media_counter = [0]
    slides: list[tuple[str, str | None, list[tuple[str, str]]]] = [
        (
            _build_pptx_cover_slide(
                title=title,
                subtitle=subtitle,
                date_label=date_label,
                watermark=slide_footer_wm,
                theme=deck_theme,
                kicker=cover_kicker,
            ),
            cover_notes,
            [],
        )
    ]

    sec_divider_idx = 0
    slide_cursor = 2
    for norm in norm_sections:
        if norm["layout"] == "section":
            sec_divider_idx += 1
            sxml = _build_pptx_divider_slide(
                section_num=sec_divider_idx,
                heading=norm["heading"],
                subtitle=norm["subtitle"] or norm["text"],
                watermark=slide_footer_wm,
                theme=deck_theme,
            )
            slides.append((sxml, norm["notes"], []))
        else:
            sxml, rels = _build_pptx_modern_slide(
                section=norm,
                deck_title=title,
                slide_num=slide_cursor,
                total_slides=total_slides,
                watermark=slide_footer_wm,
                theme=deck_theme,
                media_out=media_parts,
                media_counter=media_counter,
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
        )
        slides.append((sxml, str(tbl["notes"]) if tbl.get("notes") else None, rels))
        slide_cursor += 1

    if include_provenance_slide:
        prov_xml = _build_pptx_prov_slide(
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
        slides.append((prov_xml, None, []))

    overrides = [
        f'<Override PartName="/ppt/presentation.xml" ContentType="{_CT_PPTX_MAIN}"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    parts: dict[str, bytes] = {
        "ppt/slideMasters/slideMaster1.xml": _PPTX_SLIDE_MASTER_XML.encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _PPTX_SLIDE_MASTER_RELS.encode(),
        "ppt/slideLayouts/slideLayout1.xml": _PPTX_SLIDE_LAYOUT_XML.encode(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _PPTX_SLIDE_LAYOUT_RELS.encode(),
        "ppt/theme/theme1.xml": _PPTX_THEME_XML.encode(),
    }
    for m_path, m_bytes in media_parts:
        parts[m_path] = m_bytes
    for i, (sxml, _, extra_rels) in enumerate(slides, start=1):
        overrides.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="{_CT_SLIDE}"/>')
        parts[f"ppt/slides/slide{i}.xml"] = sxml.encode()
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = _pptx_slide_rels_xml(extra_rels).encode()

    png_default = '<Default Extension="png" ContentType="image/png"/>' if media_parts else ""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f"{png_default}"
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
        f'<p:sldSz cx="{_PPTX_SLIDE_W}" cy="{_PPTX_SLIDE_H}" type="screen16x9"/>'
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

    # Write any speaker notes with proper notesMaster wiring (M3).
    for i, (_, notes_txt, _) in enumerate(slides, start=1):
        if notes_txt:
            _write_notes_slide(parts, f"ppt/slides/slide{i}.xml", notes_txt)

    raw_bytes = _write_zip_parts(parts)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template=template,
        processor="extend-hq/extend-slides",
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        "warnings": verified.get("warnings") or [],
    }


def _pptx_ordered_slide_parts(parts: dict[str, bytes]) -> list[tuple[str, str, str]]:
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
        target = rid_to_target[rid]
        part = posixpath.normpath(posixpath.join("ppt", target))
        ordered.append((sid, rid, part))
    return ordered


def _splice_pptx_paragraph_replace(p_el: LET._Element, find_s: str, repl_s: str) -> int:
    """Run-level replacement in DrawingML `<a:p>` preserving hyperlinks (`a:hlinkClick`), fields, breaks & styling (H6)."""
    replacements = 0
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
        hit = full.find(find_s)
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
    for rpath, rbytes in parts.items():
        if not rpath.endswith(".rels") or rpath in exclude_rels:
            continue
        base_dir = posixpath.dirname(posixpath.dirname(rpath))
        try:
            root = _parse_xml(rbytes)
        except Exception:  # noqa: BLE001, S112
            continue
        for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            tgt = rel.get("Target", "")
            if tgt:
                refs.add(posixpath.normpath(posixpath.join(base_dir, tgt)))
    return refs


def mutate_pptx(
    data: bytes,
    operations: list[dict[str, Any]],
    *,
    provenance: DeliverableProvenance | None = None,
    title: str | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Mutate a `.pptx` deck with `lxml` namespace preservation (C2), run-level splicing (H6),
    clean `delete_slide` pruning (M2), proper `notesMaster`/notesSlide management (M3),
    MIP preservation (H5), and macro/OLE stripping (M6)."""
    validate_office_input_bounds(data)
    fmt = extend_slides.detect_format(data)
    if fmt != "pptx":
        raise ValueError("in-place mutation requires OOXML .pptx")
    extend_slides.parse_bundle(data, {"includeNotes": True})

    parts = _read_zip_parts(data)
    watermark = provenance.watermark if provenance else ""
    applied: list[dict[str, Any]] = []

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
            if s_filter is not None:
                si = int(s_filter)
                if si < 0 or si >= len(ordered):
                    raise ValueError("slide_index out of range")
                target_slides = [ordered[si]]
            else:
                target_slides = ordered
            hits = 0
            for _, _, spath in target_slides:
                root = _parse_xml(parts[spath])
                containers: list[LET._Element]
                if src_filter is not None:
                    containers = [
                        node
                        for node in (root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame"))
                        if (cnv := node.find(f".//{{{_NS_P}}}cNvPr")) is not None and cnv.get("id") == src_filter
                    ]
                else:
                    containers = [root]
                changed = False
                for cont in containers:
                    for p_el in cont.findall(f".//{{{_NS_A}}}p"):
                        if _splice_pptx_paragraph_replace(p_el, find_s, repl_s) > 0:
                            hits += 1
                            changed = True
                if changed:
                    parts[spath] = _to_xml_bytes(root)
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
            parts[spath] = _to_xml_bytes(root)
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
            applied.append({"index": idx, "op": op, "slide_index": s_idx, "row": row_i, "col": col_i})

        elif op == "set_speaker_notes":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            _, _, spath = ordered[s_idx]
            _write_notes_slide(parts, spath, str(op_spec.get("notes") or ""))
            applied.append({"index": idx, "op": op, "slide_index": s_idx})

        elif op == "add_slide":
            existing_nums = [
                int(m.group(1))
                for p in parts
                if (m := re.fullmatch(r"ppt/slides/slide(\d+)\.xml", p))
            ]
            next_num = (max(existing_nums) + 1) if existing_nums else 1
            new_part = f"ppt/slides/slide{next_num}.xml"
            existing_media_nums = [
                int(m.group(1))
                for p in parts
                if (m := re.fullmatch(r"ppt/media/chart(\d+)\.png", p))
            ]
            add_media: list[tuple[str, bytes]] = []
            add_counter = [max(existing_media_nums, default=0)]
            new_xml, extra_img_rels = _build_content_slide(
                heading=str(op_spec.get("heading") or op_spec.get("title") or "New Slide"),
                text=op_spec.get("text"),
                bullets=list(op_spec.get("bullets") or []) if op_spec.get("bullets") is not None else None,
                table=op_spec.get("table"),
                watermark=watermark,
                section=op_spec,
                deck_title=title or "",
                slide_num=len(ordered) + 1,
                total_slides=len(ordered) + 1,
                theme_name=op_spec.get("theme"),
                media_out=add_media,
                media_counter=add_counter,
            )
            parts[new_part] = new_xml.encode()
            for m_path, m_bytes in add_media:
                parts[m_path] = m_bytes
            if add_media and "[Content_Types].xml" in parts:
                ct_root = _parse_xml(parts["[Content_Types].xml"])
                has_png = any(
                    el.get("Extension", "").lower() == "png"
                    for el in ct_root.findall(f"{{{_NS_CT}}}Default")
                )
                if not has_png:
                    LET.SubElement(
                        ct_root,
                        f"{{{_NS_CT}}}Default",
                        {"Extension": "png", "ContentType": "image/png"},
                    )
                    parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)
            layout_target = "../slideLayouts/slideLayout1.xml"
            if ordered:
                first_rels_path = f"ppt/slides/_rels/{posixpath.basename(ordered[0][2])}.rels"
                if first_rels_path in parts:
                    for rel in _parse_xml(parts[first_rels_path]).findall(f"{{{_NS_REL}}}Relationship"):
                        if rel.get("Type") == _REL_SLIDE_LAYOUT and rel.get("Target"):
                            layout_target = rel.get("Target", layout_target)
                            break
            new_rels_root = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
            LET.SubElement(
                new_rels_root,
                f"{{{_NS_REL}}}Relationship",
                {"Id": "rId1", "Type": _REL_SLIDE_LAYOUT, "Target": layout_target},
            )
            for rid, tgt in extra_img_rels:
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": _REL_IMAGE, "Target": tgt},
                )
            parts[f"ppt/slides/_rels/slide{next_num}.xml.rels"] = _to_xml_bytes(new_rels_root)
            parts["[Content_Types].xml"] = _ensure_content_type_override(
                parts["[Content_Types].xml"], f"/{new_part}", _CT_SLIDE
            )
            parts["ppt/_rels/presentation.xml.rels"], new_rid = _ensure_relationship(
                parts["ppt/_rels/presentation.xml.rels"], _REL_SLIDE, f"slides/slide{next_num}.xml"
            )
            pres_root = _parse_xml(parts["ppt/presentation.xml"])
            sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
            if sld_lst is None:
                sld_lst = LET.SubElement(pres_root, f"{{{_NS_P}}}sldIdLst")
            existing_sids = [int(el.get("id", "0")) for el in sld_lst.findall(f"{{{_NS_P}}}sldId") if str(el.get("id", "")).isdigit()]
            next_sid = max(existing_sids, default=255) + 1
            new_sid_el = LET.Element(f"{{{_NS_P}}}sldId", {"id": str(next_sid), f"{{{_NS_OREL}}}id": new_rid})
            insert_at = op_spec.get("insert_at")
            if insert_at is not None:
                sld_lst.insert(max(0, min(int(insert_at), len(sld_lst))), new_sid_el)
            else:
                sld_lst.append(new_sid_el)
            parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
            if op_spec.get("notes"):
                _write_notes_slide(parts, new_part, str(op_spec["notes"]))
            applied.append({"index": idx, "op": op, "slide_part": new_part})

        elif op == "delete_slide":
            s_idx = int(op_spec["slide_index"])
            if s_idx < 0 or s_idx >= len(ordered):
                raise ValueError("slide_index out of range")
            if len(ordered) <= 1:
                raise ValueError("cannot delete the last remaining slide")
            sid, rid, spath = ordered[s_idx]
            pres_root = _parse_xml(parts["ppt/presentation.xml"])
            sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
            if sld_lst is not None:
                for el in list(sld_lst.findall(f"{{{_NS_P}}}sldId")):
                    if el.get("id") == sid:
                        sld_lst.remove(el)
            # M2: Also remove deleted slide id from any PowerPoint 2010+ `<p14:sectionLst>`!
            for sec_sid in list(pres_root.findall(f".//{{{_NS_P14}}}sldId")):
                if sec_sid.get("id") == sid:
                    parent = sec_sid.getparent()
                    if parent is not None:
                        parent.remove(sec_sid)
            parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)

            rels_root = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
            for rel in list(rels_root.findall(f"{{{_NS_REL}}}Relationship")):
                if rel.get("Id") == rid:
                    rels_root.remove(rel)
            parts["ppt/_rels/presentation.xml.rels"] = _to_xml_bytes(rels_root)

            # M2: Transitively prune deleted slide's notesSlide, comments, charts, diagrams, embeddings & media!
            s_rels_path = f"ppt/slides/_rels/{posixpath.basename(spath)}.rels"
            owned_prefixes = (
                "ppt/notesSlides/",
                "ppt/comments/",
                "ppt/media/",
                "ppt/charts/",
                "ppt/diagrams/",
                "ppt/embeddings/",
            )

            def _rels_targets_of(part_path: str, prefixes: tuple[str, ...] = owned_prefixes) -> list[str]:
                r_path = f"{posixpath.dirname(part_path)}/_rels/{posixpath.basename(part_path)}.rels"
                if r_path not in parts:
                    return []
                out_t: list[str] = []
                for rel in _parse_xml(parts[r_path]).findall(f"{{{_NS_REL}}}Relationship"):
                    if (rel.get("TargetMode") or "").lower() == "external":
                        continue
                    rtype = rel.get("Type", "")
                    tgt = rel.get("Target", "")
                    if not tgt or rtype in (_REL_SLIDE_LAYOUT, _REL_SLIDE_MASTER, _REL_NOTES_MASTER, _REL_THEME):
                        continue
                    resolved = posixpath.normpath(posixpath.join(posixpath.dirname(part_path), tgt))
                    if resolved.startswith(prefixes):
                        out_t.append(resolved)
                return out_t

            queue = _rels_targets_of(spath)
            parts.pop(spath, None)
            parts.pop(s_rels_path, None)
            parts["[Content_Types].xml"] = _remove_content_type_override(parts["[Content_Types].xml"], f"/{spath}")

            seen_checked: set[str] = set()
            while queue:
                cand = queue.pop(0)
                if cand in seen_checked or cand not in parts:
                    continue
                seen_checked.add(cand)
                cand_rels = f"{posixpath.dirname(cand)}/_rels/{posixpath.basename(cand)}.rels"
                still_ref = _referenced_targets_across_rels(parts, exclude_rels={cand_rels})
                if cand not in still_ref:
                    # Collect transitive dependencies of this orphaned chart/diagram/notesSlide before removing it!
                    queue.extend(_rels_targets_of(cand))
                    parts.pop(cand, None)
                    parts.pop(cand_rels, None)
                    parts["[Content_Types].xml"] = _remove_content_type_override(
                        parts["[Content_Types].xml"], f"/{cand}"
                    )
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
            # Keep `<p14:sectionLst>` consistent with the reordered slide sequence (N10)
            for sec_lst in list(pres_root.findall(f".//{{{_NS_P14}}}sectionLst")):
                parent = sec_lst.getparent()
                if parent is not None:
                    parent.remove(sec_lst)
            parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
            applied.append({"index": idx, "op": op, "order": new_order})

        else:
            raise ValueError(
                f"unsupported PowerPoint mutation op: {op}. Supported ops: "
                "replace_text, update_shape_text, update_table_cell, set_speaker_notes, "
                "add_slide, delete_slide, reorder_slides"
            )

    raw_bytes = _write_zip_parts(parts)
    final_bytes = canonicalize_ooxml_zip(
        raw_bytes,
        title=title,
        provenance=provenance,
        template="mutated_pptx",
        processor="extend-hq/extend-slides",
    )
    verified = extend_slides.parse_bundle(final_bytes, {"includeNotes": True})
    return final_bytes, {
        "family": "powerpoint",
        "processor": "extend-hq/extend-slides",
        "parser_version": verified.get("parserVersion"),
        "document_id": verified.get("documentId"),
        "operations_applied": applied,
        "slide_count": len(verified.get("slides") or []),
        "block_count": len(verified.get("blocks") or []),
        "warnings": verified.get("warnings") or [],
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
        wb = duke_sheets.Workbook.from_csv_string(data.decode("utf-8", errors="replace"))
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
