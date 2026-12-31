from __future__ import annotations

import re

from sandbox_mcp.office.formulas.function_names import (
    _XLFN_NO_AUTOPREFIX,
    _XLFN_SAFE_FUNCTIONS,
    _XLWS_SAFE_FUNCTIONS,
)
from sandbox_mcp.office.xml_names import _INVALID_SHEET_CHARS_RE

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
        if ch == "|":
            return None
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
                if not inner or "://" in inner or "\\" in inner:
                    return None
                tokens.append(("IDENT", inner))
                i = j + 1
                continue
            return None
        if ch == "%":
            tokens.append(("PERCENT", "%"))
            i += 1
            continue
        if ch in "{};":
            kind = {"{": "LBRACE", "}": "RBRACE", ";": "SEMI"}[ch]
            tokens.append((kind, ch))
            i += 1
            continue
        if body[i : i + 2] in ("<>", "<=", ">="):
            tokens.append(("OP", body[i : i + 2]))
            i += 2
            continue
        if ch in "+-*/^&=<>,:()":
            kind = {"(": "LPAREN", ")": "RPAREN", ",": "COMMA", ":": "COLON"}.get(ch, "OP")
            tokens.append((kind, ch))
            i += 1
            continue
        if ch == "#":
            if (
                tokens
                and tokens[-1][0] == "REF"
                and not tokens[-1][1].endswith("#")
                and not _ERROR_LIT_RE.match(body[i:])
            ):
                tokens[-1] = ("REF", tokens[-1][1] + "#")
                i += 1
                continue
            em = _ERROR_LIT_RE.match(body[i:])
            if not em:
                return None
            tokens.append(("ERROR", em.group(0).upper()))
            i += len(em.group(0))
            continue
        if ch.isdigit() or (ch == "." and i + 1 < n and body[i + 1].isdigit()):
            m = _NUM_RE.match(body[i:])
            if not m:
                return None
            tokens.append(("NUMBER", m.group(0)))
            i += len(m.group(0))
            continue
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
            elif (
                k < n
                and body[k] == "("
                and ident.upper() in _XLFN_SAFE_FUNCTIONS
                and ident.upper() not in _XLFN_NO_AUTOPREFIX
            ):
                out.append(f"_xlfn.{ident.upper()}")
            else:
                out.append(ident)
            i = end
            continue
        out.append(ch)
        i += 1
    return "".join(out)
