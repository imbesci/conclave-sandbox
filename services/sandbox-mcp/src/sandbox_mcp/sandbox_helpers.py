"""Pre-installed concise helper library available inside every Conclave Python sandbox as ``conclave_helpers``.

Usage inside sandbox cells::

    import conclave_helpers as ch

    ch.inspect_files()                       # inspect all data/ files in one call
    df = ch.load_table("data/book.xlsx")     # load CSV/XLSX/Parquet/JSON cleanly

    wb = ch.ExcelReport("Q4 Portfolio Review", subtitle="As of Dec 31, 2026")
    ws = wb.add_sheet("Summary", title="Portfolio Summary")
    wb.add_kpis(ws, [("Total NAV", 344.2, "$M"), ("Gross Leverage", 4.1, "x")])
    wb.add_table(ws, df, formats={"NAV": "$M", "Margin": "%"}, total_row=True)
    wb.save("portfolio_review.xlsx")

    ch.save_bar("exposure.png", labels, {"Current": vals}, title="Exposure ($M)", fmt="$M")
    # totals: which bars are not changes but totals, here the opening and the closing one
    ch.save_waterfall("bridge.png", stages, values, totals=[0, -1], title="Leverage Bridge", fmt="x")

Standard library at import time; heavy libraries (openpyxl, matplotlib, pandas) are imported lazily on first use.
"""

from __future__ import annotations

import csv
import glob
import io
import itertools
import json
import math
import os
import re
from collections.abc import Iterable
from datetime import date, datetime, time
from decimal import Decimal
from typing import Any

PALETTE = [
    "#1B365D",  # deep institutional navy
    "#2B6CB0",  # steel blue
    "#0F766E",  # muted teal
    "#B45309",  # warm amber
    "#BE123C",  # muted crimson
    "#475569",  # cool slate
    "#6D28D9",  # muted indigo
    "#047857",  # emerald
]

_THEMES: dict[str, dict[str, str]] = {
    "navy": {
        "primary": "1B365D",
        "accent": "2B6CB0",
        "header_fg": "FFFFFF",
        "zebra": "F8FAFC",
        "total_bg": "EEF2F6",
        "kpi_bg": "F1F5F9",
        "border": "CBD5E1",
        "text": "0F172A",
        "muted": "64748B",
    },
    "slate": {
        "primary": "1E293B",
        "accent": "334155",
        "header_fg": "FFFFFF",
        "zebra": "F8FAFC",
        "total_bg": "F1F5F9",
        "kpi_bg": "F1F5F9",
        "border": "CBD5E1",
        "text": "0F172A",
        "muted": "64748B",
    },
    "forest": {
        "primary": "14532D",
        "accent": "15803D",
        "header_fg": "FFFFFF",
        "zebra": "F0FDF4",
        "total_bg": "DCFCE7",
        "kpi_bg": "F0FDF4",
        "border": "BBF7D0",
        "text": "0F172A",
        "muted": "475569",
    },
}

EXCEL_FORMATS: dict[str, str] = {
    "$": "$#,##0;($#,##0);\"-\"",
    "$0": "$#,##0;($#,##0);\"-\"",
    "$2": "$#,##0.00;($#,##0.00);\"-\"",
    "$M": "$#,##0.0;($#,##0.0);\"-\"",
    "$K": "$#,##0.0;($#,##0.0);\"-\"",
    "$B": "$#,##0.00;($#,##0.00);\"-\"",
    "%": "0.0%",
    "%0": "0%",
    "%2": "0.00%",
    "%pts": '0.0"%"',
    "%pts0": '0"%"',
    "bps": "#,##0\" bps\"",
    "x": "0.0\"x\"",
    "x2": "0.00\"x\"",
    "int": "#,##0;(#,##0);\"-\"",
    "dec": "#,##0.00;(#,##0.00);\"-\"",
    "dec1": "#,##0.0;(#,##0.0);\"-\"",
    "date": "yyyy-mm-dd",
}

_UNSAFE_FORMULA_FUNCS = frozenset({
    "WEBSERVICE", "HYPERLINK", "IMPORTXML", "IMPORTHTML", "IMPORTDATA", "IMPORTFEED", "IMPORTRANGE",
    "ENCODEURL", "FILTERXML", "IMAGE", "RTD", "DDE", "CALL", "REGISTER", "REGISTER.ID", "EUROCONVERT",
    "SQL.REQUEST", "CUBEVALUE", "CUBEMEMBER", "CUBESET", "CUBERANKEDMEMBER", "CUBEMEMBERPROPERTY",
    "CUBEKPIMEMBER", "CUBESETCOUNT", "STOCKHISTORY", "FIELDVALUE", "EXEC", "CMD", "SYSTEM",
    "EVALUATE", "PY", "INDIRECT", "OFFSET", "INFO", "CELL", "FILES", "FOPEN", "FREAD", "FWRITE",
    "GET.WORKBOOK", "GET.CELL", "GET.DOCUMENT", "GET.NAME", "SET.NAME", "RUN",
})
_UNSAFE_QUOTED_SHEET_RE = re.compile(r"\[[^\]]*\]|https?://|ftp://|file:|\\\\|//|^[A-Za-z]:[\\/]", re.IGNORECASE)
_UNSAFE_FUNC_CALL_RE = re.compile(r"(?<![A-Za-z0-9_.])([A-Za-z_][A-Za-z0-9_.]*)\s*\(")
_UNSAFE_STRUCT_EXT_RE = re.compile(r"https?://|ftp://|file:|\\\\|//|\||[A-Za-z]:[\\/]", re.IGNORECASE)
_AFTER_BRACKET_BANG_RE = re.compile(r"^\s*[^+\-*/&,)=<>^;{}\s\[\]]+!")
_ILLEGAL_XL_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_ROW_TMPL_RE = re.compile(r"\{(?:r|row)([+-]\d+)?\}")
_CELL_COL_TMPL_RE = re.compile(r"(?<![A-Za-z0-9_!'])\$?([A-Za-z]{1,3})\$?\{(?:r|row)\}")
_RATIO_FORMATS = frozenset({"%", "%0", "%2", "%pts", "%pts0", "x", "x2", "bps"})
_XLWS_PREFIX_FUNCS = frozenset({"FILTER", "SORT"})
_XLFN_PREFIX_FUNCS = frozenset({
    "IFS", "IFNA", "XLOOKUP", "XMATCH", "MAXIFS", "MINIFS", "SWITCH", "TEXTJOIN", "CONCAT",
    "TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT", "SORTBY", "UNIQUE", "LET", "SEQUENCE", "TAKE", "DROP",
    "HSTACK", "VSTACK", "CHOOSECOLS", "CHOOSEROWS", "TOCOL", "TOROW", "STDEV.S", "STDEV.P", "VAR.S",
    "VAR.P", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC", "PERCENTRANK.INC",
    "PERCENTRANK.EXC", "RANK.EQ", "RANK.AVG", "MODE.SNGL", "COVARIANCE.P", "COVARIANCE.S",
    "CONFIDENCE.NORM", "CONFIDENCE.T", "ERF.PRECISE", "ERFC.PRECISE", "FORECAST.LINEAR",
    "NORM.S.DIST", "NORM.S.INV", "NORM.DIST", "NORM.INV", "T.DIST", "T.DIST.2T", "T.INV", "T.INV.2T",
    "LOGNORM.DIST", "LOGNORM.INV", "EXPON.DIST", "POISSON.DIST", "BINOM.DIST", "CHISQ.DIST", "F.DIST",
    "CEILING.MATH", "FLOOR.MATH", "DAYS", "ISOWEEKNUM", "PDURATION", "RRI", "XOR",
    "NUMBERVALUE", "UNICHAR", "UNICODE",
})
_DYNAMIC_ARRAY_FUNCS = frozenset({
    "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "TAKE", "DROP",
    "HSTACK", "VSTACK", "CHOOSECOLS", "CHOOSEROWS", "TOCOL", "TOROW", "TEXTSPLIT", "ANCHORARRAY",
})
_XLFN_IDENT_RE = re.compile(r"(?:[^\W\d]|[_$])(?:\w|[.$])*")
_SPILL_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}$")
_ERROR_LITERAL_RE = re.compile(r"^#(?:N/A|REF!|DIV/0!|VALUE!|NAME\?|NUM!|NULL!|CALC!|SPILL!)", re.IGNORECASE)


def _lex_formula_parts(body: str) -> list[tuple[str, str]]:
    """Tokenize an Excel formula body preserving exact whitespace/punctuation for safe AST-free rewrites."""
    toks: list[tuple[str, str]] = []
    i = 0
    n = len(body)
    while i < n:
        ch = body[i]
        if ch.isspace():
            j = i + 1
            while j < n and body[j].isspace():
                j += 1
            toks.append(("WS", body[i:j]))
            i = j
            continue
        if ch == '"':
            j = i + 1
            while j < n:
                if body[j] == '"':
                    if j + 1 < n and body[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            toks.append(("STRING", body[i : j + 1]))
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
            if j + 1 < n and body[j + 1] == "!":
                toks.append(("SHEET", body[i : j + 2]))
                i = j + 2
            else:
                toks.append(("QUOTED", body[i : j + 1]))
                i = j + 1
            continue
        if ch == "[":
            j = i + 1
            depth = 1
            while j < n and depth > 0:
                c = body[j]
                if c == "'" and j + 1 < n and body[j + 1] in ("'", "[", "]", "#", "@"):
                    j += 2
                    continue
                if c == "[":
                    depth += 1
                elif c == "]":
                    depth -= 1
                j += 1
            toks.append(("STRUCT", body[i:j]))
            i = j
            continue
        if ch == "#":
            em = _ERROR_LITERAL_RE.match(body[i:])
            if em:
                toks.append(("ERROR", em.group(0)))
                i += len(em.group(0))
                continue
            toks.append(("HASH", "#"))
            i += 1
            continue
        m = _XLFN_IDENT_RE.match(body, i)
        if m:
            ident = m.group(0)
            end = m.end()
            if end < n and body[end] == "!":
                toks.append(("SHEET", ident + "!"))
                i = end + 1
            else:
                toks.append(("IDENT", ident))
                i = end
            continue
        toks.append(("PUNCT", ch))
        i += 1
    return toks


def _normalize_xlfn_formula(expr: str) -> str:
    """Normalize Excel 2013+/365 formulas into OOXML-compliant storage form:
    - Prefixes modern functions (`XLOOKUP`, `STDEV.S`, `FILTER`, `SORT`, etc.) with `_xlfn.` / `_xlfn._xlws.`
    - Converts spill-range refs (`B2#`, `'Sheet 1'!$B$2#`) into `_xlfn.ANCHORARRAY(...)`
    - Prefixes `LET(...)` local variables with `_xlpm.` on declarations and references (M-3, M-4)."""
    if not expr.startswith("="):
        return expr
    toks = _lex_formula_parts(expr[1:])
    n = len(toks)

    def _next_non_ws(idx: int) -> tuple[int, tuple[str, str]] | tuple[None, None]:
        k = idx + 1
        while k < n and toks[k][0] == "WS":
            k += 1
        return (k, toks[k]) if k < n else (None, None)

    def _prev_non_ws(idx: int) -> tuple[int, tuple[str, str]] | tuple[None, None]:
        k = idx - 1
        while k >= 0 and toks[k][0] == "WS":
            k -= 1
        return (k, toks[k]) if k >= 0 else (None, None)

    out: list[str] = ["="]
    call_stack: list[dict[str, Any]] = []
    pending_func: str | None = None
    i = 0
    while i < n:
        kind, text = toks[i]
        if kind == "SHEET":
            # Combine `'Sheet'!B2#` / `Sheet2!$B$2#` into `_xlfn.ANCHORARRAY(...)`.
            if (
                i + 2 < n
                and toks[i + 1][0] == "IDENT"
                and _SPILL_CELL_REF_RE.fullmatch(toks[i + 1][1])
                and toks[i + 2][0] == "HASH"
            ):
                out.append(f"_xlfn.ANCHORARRAY({text}{toks[i + 1][1]})")
                i += 3
                continue
            out.append(text)
            i += 1
            continue
        if kind == "IDENT":
            # Spill ref `B2#` -> `_xlfn.ANCHORARRAY(B2)`.
            if (
                _SPILL_CELL_REF_RE.fullmatch(text)
                and i + 1 < n
                and toks[i + 1][0] == "HASH"
            ):
                out.append(f"_xlfn.ANCHORARRAY({text})")
                i += 2
                continue
            _nk, ntok = _next_non_ws(i)
            # Function call
            if ntok is not None and ntok == ("PUNCT", "("):
                up = text.upper()
                base = up.removeprefix("_XLFN._XLWS.").removeprefix("_XLFN.")
                if up in _XLWS_PREFIX_FUNCS:
                    out.append(f"_xlfn._xlws.{up}")
                elif up in _XLFN_PREFIX_FUNCS:
                    out.append(f"_xlfn.{up}")
                else:
                    out.append(text)
                pending_func = base
                i += 1
                continue
            # Structured table name `Table1[...]` or sheet-prefixed ref
            _pk, ptok = _prev_non_ws(i)
            is_table_name = i + 1 < n and toks[i + 1][0] == "STRUCT"
            after_sheet = ptok is not None and ptok[0] == "SHEET"
            if not is_table_name and not after_sheet:
                low = text.lower()
                in_let_bind = (
                    bool(call_stack)
                    and call_stack[-1]["is_let"]
                    and call_stack[-1]["arg_idx"] % 2 == 0
                    and ptok in (("PUNCT", "("), ("PUNCT", ","))
                    and ntok == ("PUNCT", ",")
                )
                if in_let_bind:
                    if low.startswith("_xlpm."):
                        call_stack[-1]["locals"].add(low.removeprefix("_xlpm."))
                        out.append(text)
                    else:
                        call_stack[-1]["locals"].add(low)
                        out.append(f"_xlpm.{text}")
                    i += 1
                    continue
                all_locals: set[str] = set()
                for fr in call_stack:
                    if fr["locals"]:
                        all_locals |= fr["locals"]
                if low in all_locals and low not in ("true", "false") and not low.startswith("_xlpm."):
                    out.append(f"_xlpm.{text}")
                    i += 1
                    continue
            out.append(text)
            i += 1
            continue
        if kind == "PUNCT":
            if text in ("(", "{"):
                call_stack.append({"is_let": text == "(" and pending_func == "LET", "arg_idx": 0, "locals": set()})
                pending_func = None
            elif text == ",":
                if call_stack:
                    call_stack[-1]["arg_idx"] += 1
            elif text in (")", "}"):
                if call_stack:
                    call_stack.pop()
            else:
                pending_func = None
            out.append(text)
            i += 1
            continue
        if kind != "WS":
            pending_func = None
        out.append(text)
        i += 1
    return "".join(out)


def _uses_dynamic_array_func(expr: str) -> bool:
    """Return True if a normalized Excel formula invokes any dynamic-array function (`FILTER`, `SORT`,
    `UNIQUE`, `SEQUENCE`, `ANCHORARRAY`, etc.) that requires OOXML `t="array"` + `cm="1"` + `xl/metadata.xml`."""
    if not isinstance(expr, str) or not expr.startswith("="):
        return False
    toks = _lex_formula_parts(expr[1:])
    n = len(toks)
    for i, (kind, text) in enumerate(toks):
        if kind != "IDENT":
            continue
        k = i + 1
        while k < n and toks[k][0] == "WS":
            k += 1
        if k < n and toks[k] == ("PUNCT", "("):
            base = text.upper().removeprefix("_XLFN._XLWS.").removeprefix("_XLFN.")
            if base in _DYNAMIC_ARRAY_FUNCS:
                return True
    return False


_DA_METADATA_XML = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    b' xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    b'<metadataTypes count="1">'
    b'<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1"'
    b' merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'
    b"</metadataTypes>"
    b'<futureMetadata name="XLDAPR" count="1">'
    b"<bk><extLst>"
    b'<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    b'<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>'
    b"</ext></extLst></bk>"
    b"</futureMetadata>"
    b'<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
    b"</metadata>"
)


def _inject_dynamic_array_metadata(path: str, da_cells: set[tuple[str, str]]) -> None:
    """Add Excel 365 dynamic-array `xl/metadata.xml` (`XLDAPR`) and `cm="1"` attributes on spilling cells (M-3)."""
    import zipfile
    from xml.etree import ElementTree as ET

    if not da_cells:
        return
    ns_s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"

    try:
        from lxml import etree as _ET  # type: ignore[import-untyped]

        def _parse(b: bytes):
            return _ET.fromstring(b)

        def _dump(el) -> bytes:
            return _ET.tostring(el, encoding="UTF-8", xml_declaration=True, standalone=True)
    except Exception:  # noqa: BLE001
        ET.register_namespace("", ns_s)

        def _parse(b: bytes):
            return ET.fromstring(b)

        def _dump(el) -> bytes:
            return ET.tostring(el, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(path, "r") as zin:
        entries = [(info, zin.read(info.filename)) for info in zin.infolist()]
    by_name = {info.filename: data for info, data in entries}

    # Map sheet title -> worksheet XML path via xl/workbook.xml + xl/_rels/workbook.xml.rels
    wb_root = _parse(by_name["xl/workbook.xml"])
    rels_root = _parse(by_name["xl/_rels/workbook.xml.rels"])
    rid_to_target: dict[str, str] = {}
    used_rids: set[int] = set()
    has_meta_rel = False
    for rel in rels_root.findall(f"{{{ns_rel}}}Relationship"):
        rid = rel.get("Id") or ""
        if rid.startswith("rId") and rid[3:].isdigit():
            used_rids.add(int(rid[3:]))
        tgt = rel.get("Target") or ""
        if (rel.get("Type") or "").endswith("/sheetMetadata"):
            has_meta_rel = True
        rid_to_target[rid] = tgt.lstrip("/") if tgt.startswith("/") else f"xl/{tgt}"

    cells_by_part: dict[str, set[str]] = {}
    for sh in wb_root.findall(f".//{{{ns_s}}}sheet"):
        name = sh.get("name") or ""
        rid = sh.get(f"{{{ns_r}}}id") or ""
        part = rid_to_target.get(rid)
        if not part:
            continue
        coords = {coord for sname, coord in da_cells if sname == name}
        if coords:
            cells_by_part[part] = coords

    if not cells_by_part:
        return

    # Stamp `cm="1"` onto every dynamic-array `<c r="...">` cell
    for part, coords in cells_by_part.items():
        if part not in by_name:
            continue
        s_root = _parse(by_name[part])
        changed = False
        for c_el in s_root.findall(f".//{{{ns_s}}}c"):
            if c_el.get("r") in coords:
                c_el.set("cm", "1")
                changed = True
        if changed:
            by_name[part] = _dump(s_root)

    # Add `xl/metadata.xml`, relationship, and ContentTypes override
    by_name["xl/metadata.xml"] = _DA_METADATA_XML
    if not has_meta_rel:
        nxt = 1
        while nxt in used_rids:
            nxt += 1
        rel_el = rels_root.makeelement(
            f"{{{ns_rel}}}Relationship",
            {
                "Id": f"rId{nxt}",
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata",
                "Target": "metadata.xml",
            },
        )
        rels_root.append(rel_el)
        by_name["xl/_rels/workbook.xml.rels"] = _dump(rels_root)

    ct_root = _parse(by_name["[Content_Types].xml"])
    has_ct = any(ov.get("PartName") == "/xl/metadata.xml" for ov in ct_root.findall(f"{{{ns_ct}}}Override"))
    if not has_ct:
        ov_el = ct_root.makeelement(
            f"{{{ns_ct}}}Override",
            {
                "PartName": "/xl/metadata.xml",
                "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
            },
        )
        ct_root.append(ov_el)
        by_name["[Content_Types].xml"] = _dump(ct_root)

    tmp_out = path + ".tmp"
    with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        written: set[str] = set()
        for info, _orig in entries:
            zout.writestr(info, by_name[info.filename])
            written.add(info.filename)
        if "xl/metadata.xml" not in written:
            zout.writestr("xl/metadata.xml", by_name["xl/metadata.xml"])
    os.replace(tmp_out, path)


def _is_ratio_format(spec: str | None) -> bool:
    if not spec:
        return False
    if spec in _RATIO_FORMATS:
        return True
    nf = _excel_fmt(spec) or spec
    low = nf.lower()
    if "%" in nf or "bps" in low:
        return True
    stripped = re.sub(r"\\(.)", r"\1", low).replace('"', "")
    return bool(re.search(r"0(?:\.0+)?\s*x(?:\s|$|;)", stripped))


# Headers of columns whose sum means nothing. A bare "Year" or "Rank", not "Year 1" or "FY2024", which head amounts.
_NAMES_ROWS_RE = re.compile(
    r"(?:(?:fiscal|calendar|reporting|vintage|maturity|founding|as of)\s+)?(?:years?|fy|cy|yrs?|quarters?|qtrs?|months?|weeks?|dates?|periods?"
    r"|vintages?|rank(?:ing)?|ids?|nos?\.?|#|codes?|cusip|isin|zip(?: code)?)",
    re.IGNORECASE,
)
_YEAR_WORD_RE = re.compile(r"(?<![a-z])(?:years?|yrs?|fy|vintages?|maturit(?:y|ies)|founded|built|established|since|due|expir(?:y|es|ation))(?![a-z]| ?\d)", re.IGNORECASE)
_RATE_NAME_RE = re.compile(
    r"%|\(x\)|(?<![a-z])(?:multiples?|ratios?|leverage|coverage|margins?|rates?|yields?|spreads?|average|avg|mean|median|irr|moic|tvpi|dpi|beta"
    r"|duration|dso|dpo|dscr|ltv|wacc|cagr|bps|pct|percent(?:age)?|growth$"
    r"|ev ?/ ?[a-z]+|p ?/ ?e|debt ?/ ?ebitda)(?![a-z])",
    re.IGNORECASE,
)
_PART_OF_WHOLE_RE = re.compile(r"% of|(?:share|percent(?:age)?|pct) of|weight|allocation", re.IGNORECASE)


_EACH_RE = re.compile(r"(?<![a-z])(?:unit|share|strike|closing|entry|exit) prices?(?![a-z])|(?<![a-z])(?:prices? )?per (?:share|unit)", re.IGNORECASE)
_BASIS_POINTS_RE = re.compile(r"(?i:(?<![a-z])bps(?![a-z])|\(bp\))|(?<![A-Za-z])bp(?![A-Za-z])")  # "BP" is a company
_OWED_RE = re.compile(r"(?<![a-z])(?:amounts?|balances?|payments?|principal|interest|fees?|tax(?:es)?) due(?![a-z])", re.IGNORECASE)
_AMOUNT_NAME_RE = re.compile(
    r"run[ -]?rate|margin (?:loan|call|debt|balance)|[$€£¥]|(?<![a-z])(?:notional|revenues?|amounts?|expenses?|costs?|income|profit|balance)(?![a-z])",
    re.IGNORECASE,
)


def adds_up(header: str, values: list[float], *, money: bool = False) -> bool:
    """Whether the sum of a column says anything: not that of years, ranks, multiples or rates. ``money``: its cells are
    shown as amounts."""
    name = re.sub(r"[\s_]+", " ", header).strip()
    if _NAMES_ROWS_RE.fullmatch(name):
        return False
    if values and _YEAR_WORD_RE.search(_OWED_RE.sub("", name)) and all(v == int(v) and 1900 <= v <= 2100 for v in values):
        return False
    if _EACH_RE.search(name) or _BASIS_POINTS_RE.search(name):
        return False
    if money or _AMOUNT_NAME_RE.search(name) or _PART_OF_WHOLE_RE.search(name) or not _RATE_NAME_RE.search(name):
        return True
    return any(abs(v) > 100 for v in values)  # such numbers are amounts: "Gross margin" in dollars


def _formula_is_unsafe(expr: str) -> bool:
    """Lexical scanner rejecting network/DDE/external-workbook/command/dynamic-eval formulas while properly
    handling quoted strings, quoted sheet names, `_xlfn.`/`_xll.` prefixes, and structured table refs."""
    out: list[str] = []
    i = 0
    n = len(expr)
    while i < n:
        ch = expr[i]
        if ch == '"':
            i += 1
            closed = False
            while i < n:
                if expr[i] == '"':
                    if i + 1 < n and expr[i + 1] == '"':
                        i += 2
                        continue
                    closed = True
                    i += 1
                    break
                i += 1
            if not closed:
                return True
            out.append('""')
        elif ch == "'":
            i += 1
            closed = False
            buf: list[str] = []
            while i < n:
                if expr[i] == "'":
                    if i + 1 < n and expr[i + 1] == "'":
                        buf.append("'")
                        i += 2
                        continue
                    closed = True
                    i += 1
                    break
                buf.append(expr[i])
                i += 1
            if not closed:
                return True
            sheet_content = "".join(buf)
            if _UNSAFE_QUOTED_SHEET_RE.search(sheet_content):
                return True
            out.append("'S'")
        elif ch == "[":
            # Scan balanced structured table reference `[...]` (max depth 2, honoring Excel `'` single-char escape)
            # while blocking external workbook references `[book.xlsx]Sheet1!A1` and quote-desync bypasses.
            prev_ch = expr[i - 1] if i > 0 else ""
            has_table_prefix = bool(prev_ch and (prev_ch.isalnum() or prev_ch in ("_", ".")))
            if not has_table_prefix and expr[i : i + 2] not in ("[@", "[#", "[["):
                return True
            j = i + 1
            depth = 1
            sbuf: list[str] = []
            while j < n and depth > 0:
                c = expr[j]
                if c == "'" and j + 1 < n and expr[j + 1] in ("'", "[", "]", "#", "@"):
                    sbuf.append(expr[j + 1])
                    j += 2
                    continue
                if c == "[":
                    depth += 1
                    if depth > 2:
                        return True
                    sbuf.append(c)
                    j += 1
                    continue
                if c == "]":
                    depth -= 1
                    if depth > 0:
                        sbuf.append(c)
                    j += 1
                    continue
                if c in ("\n", "\r", "|"):
                    return True
                sbuf.append(c)
                j += 1
            if depth != 0:
                return True
            inner = "".join(sbuf)
            if (not inner and not has_table_prefix) or _UNSAFE_STRUCT_EXT_RE.search(inner) or _AFTER_BRACKET_BANG_RE.match(expr[j:]):
                return True
            out.append("[COL]")
            i = j
        elif ch in ("]", "|"):
            return True
        else:
            out.append(ch)
            i += 1
    stripped = "".join(out)
    if "##" in stripped:
        return True
    for m in _UNSAFE_FUNC_CALL_RE.finditer(stripped):
        fn = m.group(1).upper()
        if fn.startswith("_XLL."):
            return True
        fn = fn.removeprefix("_XLFN._XLWS.").removeprefix("_XLFN.")
        if fn in _UNSAFE_FORMULA_FUNCS:
            return True
    return False


def _clean_sheet_name(name: str) -> str:
    cleaned = _ILLEGAL_XL_CTRL_RE.sub("", str(name))
    return re.sub(r"[:\\/?*\[\]]", " ", cleaned).strip()[:31] or "Sheet"


def _unique_sheet_name(name: str, existing: Iterable[str]) -> str:
    """Clean and deduplicate an Excel worksheet title while strictly preserving the 31-character Excel limit (M-5)."""
    base = _clean_sheet_name(name)
    taken = {str(s).lower() for s in existing}
    if base.lower() not in taken:
        return base
    n = 2
    while True:
        suffix = f" ({n})"
        cand = f"{base[: 31 - len(suffix)].rstrip()}{suffix}"
        if cand.lower() not in taken:
            return cand
        n += 1


def _dedupe_columns(cols: list[Any]) -> list[str]:
    used: set[str] = set()
    out: list[str] = []
    for raw in cols:
        base = str(raw).strip()
        cand = base
        n = 2
        while cand in used:
            cand = f"{base}_{n}"
            n += 1
        used.add(cand)
        out.append(cand)
    return out


def _render_row_formula(tmpl: str, cur_r: int) -> str:
    return _ROW_TMPL_RE.sub(lambda m: str(cur_r + int(m.group(1) or 0)), tmpl)


class Formula:
    """Explicit wrapper marking a string as an intentional Excel formula for ``ExcelReport``."""

    def __init__(self, expr: str) -> None:
        raw = str(expr).strip()
        if not raw.startswith("="):
            raw = "=" + raw
        if _formula_is_unsafe(raw):
            raise ValueError(f"Unsafe Excel formula blocked: {raw[:80]}")
        self.expr = _normalize_xlfn_formula(raw)


def _safe_cell_value(val: Any, *, allow_formula: bool = False) -> Any:
    """Normalize scalars/NA/tz-aware datetimes and keep non-formula values safe for openpyxl cells."""
    if isinstance(val, Formula):
        return val.expr
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    # Handle pandas NA / NaT cleanly without eagerly importing pandas.
    tname = type(val).__name__
    tmod = type(val).__module__.split(".")[0]
    if tname in ("NAType", "NaTType") or (tmod in ("pandas", "numpy") and str(val) in ("<NA>", "NaT")):
        return None
    if isinstance(val, Decimal):
        return val if val.is_finite() else None
    if isinstance(val, (int, float)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return None
        return val
    # Convert numpy datetime64 cleanly into naive Python datetime (calling .item() on ns datetime64 returns raw int!).
    if tname == "datetime64" and tmod == "numpy":
        s_val = str(val)
        if s_val == "NaT":
            return None
        try:
            import pandas as pd

            return pd.Timestamp(val).to_pydatetime().replace(tzinfo=None)
        except Exception:  # noqa: BLE001
            return datetime.fromisoformat(s_val[:26])
    if tname == "timedelta64" and tmod == "numpy":
        s_val = str(val)
        if s_val == "NaT":
            return None
        try:
            import pandas as pd

            return str(pd.Timedelta(val))
        except Exception:  # noqa: BLE001
            return s_val
    # Convert pandas Period to clean string.
    if tname == "Period" and tmod == "pandas":
        return _ILLEGAL_XL_CTRL_RE.sub("", str(val))
    # Strip timezone from tz-aware datetime / pandas Timestamp (openpyxl raises on tz-aware datetimes).
    if hasattr(val, "tzinfo") and getattr(val, "tzinfo", None) is not None:
        to_py = getattr(val, "to_pydatetime", None)
        dt = to_py() if callable(to_py) else val
        return dt.replace(tzinfo=None)
    if isinstance(val, (datetime, date, time)):
        return val
    # Convert numpy / pandas scalar values cleanly without importing numpy/pandas eagerly.
    item_fn = getattr(val, "item", None)
    if callable(item_fn) and tmod in ("numpy", "pandas"):
        try:
            return _safe_cell_value(item_fn(), allow_formula=allow_formula)
        except Exception:  # noqa: BLE001
            return _ILLEGAL_XL_CTRL_RE.sub("", str(val))
    if isinstance(val, str):
        clean_str = _ILLEGAL_XL_CTRL_RE.sub("", val)
        if allow_formula and clean_str.startswith("="):
            if _formula_is_unsafe(clean_str):
                raise ValueError(f"Unsafe Excel formula blocked: {clean_str[:80]}")
            return _normalize_xlfn_formula(clean_str)
        return clean_str
    if isinstance(val, (list, tuple, set, frozenset, dict)):
        try:
            raw_json = json.dumps(list(val) if isinstance(val, (set, frozenset)) else val, default=str)
        except (TypeError, ValueError):
            raw_json = str(val)
        return _ILLEGAL_XL_CTRL_RE.sub("", raw_json)
    # Any other Python object (pd.Interval, UUID, Enum, custom classes) -> clean string so openpyxl never crashes.
    return _ILLEGAL_XL_CTRL_RE.sub("", str(val))


def _assign_cell(
    ws: Any,
    row: int,
    column: int,
    val: Any,
    *,
    allow_formula: bool = False,
    da_cells: set[tuple[Any, str]] | None = None,
) -> Any:
    """Write a cell safely: non-formula strings starting with '=' stay plain text with ``quotePrefix=True``
    (never evaluated by Excel, no visible literal apostrophe), while dynamic-array formulas (`FILTER`/`SORT`/
    `ANCHORARRAY`/etc.) are written as `ArrayFormula` and tracked for `xl/metadata.xml` (`cm="1"`, M-3)."""
    safe = _safe_cell_value(val, allow_formula=allow_formula)
    if allow_formula and isinstance(safe, str) and _uses_dynamic_array_func(safe):
        from openpyxl.worksheet.formula import ArrayFormula

        cell = ws.cell(row=row, column=column)
        cell.value = ArrayFormula(cell.coordinate, safe)
        if da_cells is not None:
            da_cells.add((ws, cell.coordinate))
        return cell
    cell = ws.cell(row=row, column=column, value=safe)
    if isinstance(safe, str) and not allow_formula and safe.startswith("="):
        cell.data_type = "s"
        cell.quotePrefix = True
    return cell


def _excel_fmt(spec: str | None) -> str | None:
    if not spec:
        return None
    return EXCEL_FORMATS.get(spec, spec)


def _is_numeric(val: Any) -> bool:
    if isinstance(val, bool) or val is None:
        return False
    if isinstance(val, Decimal):
        return val.is_finite()
    if isinstance(val, (int, float)):
        return not (isinstance(val, float) and (math.isnan(val) or math.isinf(val)))
    item_fn = getattr(val, "item", None)
    if callable(item_fn) and type(val).__module__.split(".")[0] in ("numpy", "pandas"):
        try:
            inner = item_fn()
            return isinstance(inner, (int, float)) and not isinstance(inner, bool)
        except Exception:  # noqa: BLE001
            return False
    return False


def _tabularize(data: Any, headers: list[str] | None = None) -> tuple[list[str], list[list[Any]]]:
    """Normalize a DataFrame, Series, column dict, list of dicts, or list of sequences into ``(headers, rows)``."""
    # pandas Series (e.g. `df["x"].value_counts()`) -> DataFrame cleanly
    if hasattr(data, "to_frame") and not hasattr(data, "columns"):
        data = data.to_frame()
    # pandas DataFrame duck-typing (avoids eager pandas import)
    if hasattr(data, "columns") and hasattr(data, "itertuples") and hasattr(data, "values"):
        frame = data
        idx = getattr(frame, "index", None)
        if headers is None and idx is not None:
            idx_type = type(idx).__name__
            if idx_type == "MultiIndex":
                idx_names = list(getattr(idx, "names", ()))
                has_name = any(n is not None for n in idx_names)
                has_non_int = any(
                    getattr(getattr(lvl, "dtype", None), "kind", "O") not in ("i", "u")
                    for lvl in getattr(idx, "levels", ())
                )
                should_reset = has_name or has_non_int
            elif idx_type == "RangeIndex":
                should_reset = getattr(idx, "name", None) is not None
            else:
                has_name = getattr(idx, "name", None) is not None
                dtype_kind = getattr(getattr(idx, "dtype", None), "kind", "O")
                # Never reset unnamed integer indexes left by sort_values/filtering/dropna/concat (H-A).
                should_reset = has_name or (len(idx) > 0 and dtype_kind not in ("i", "u"))
            if should_reset:
                existing_cols = set(frame.columns)
                if idx_type == "MultiIndex":
                    # Drop MultiIndex levels already present as identical columns (e.g. set_index(..., drop=False), M2).
                    keep_levels: list[int] = []
                    for k, nm in enumerate(getattr(idx, "names", ())):
                        if nm is not None and nm in existing_cols:
                            try:
                                if list(idx.get_level_values(k)) == list(frame[nm]):
                                    continue
                            except Exception:  # noqa: BLE001, S110
                                pass
                        keep_levels.append(k)
                    if keep_levels:
                        drop_levels = [k for k in range(len(getattr(idx, "names", ()))) if k not in keep_levels]
                        frame = frame.copy()
                        if drop_levels:
                            frame.index = frame.index.droplevel(drop_levels)
                        used = set(existing_cols)
                        if type(frame.index).__name__ == "MultiIndex":
                            new_names: list[str] = []
                            for k, nm in enumerate(getattr(frame.index, "names", ())):
                                cand = str(nm) if nm is not None else f"level_{k}"
                                base = cand
                                n_i = 2
                                while cand in used:
                                    cand = f"{base}_{n_i}"
                                    n_i += 1
                                used.add(cand)
                                new_names.append(cand)
                            frame.index = frame.index.set_names(new_names)
                        else:
                            nm = getattr(frame.index, "name", None)
                            if nm is not None and nm in existing_cols:
                                cand = f"{nm}_index"
                                n_i = 2
                                while cand in existing_cols:
                                    cand = f"{nm}_index_{n_i}"
                                    n_i += 1
                                frame.index = frame.index.rename(cand)
                        frame = frame.reset_index()
                else:
                    nm = getattr(idx, "name", None)
                    if nm is not None and nm in existing_cols:
                        try:
                            same_col = list(idx) == list(frame[nm])
                        except Exception:  # noqa: BLE001
                            same_col = False
                        if not same_col:
                            cand = f"{nm}_index"
                            n_i = 2
                            while cand in existing_cols:
                                cand = f"{nm}_index_{n_i}"
                                n_i += 1
                            frame = frame.copy()
                            frame.index = frame.index.rename(cand)
                            frame = frame.reset_index()
                    else:
                        if nm is None and "index" in existing_cols:
                            cand = "index_1"
                            n_i = 2
                            while cand in existing_cols:
                                cand = f"index_{n_i}"
                                n_i += 1
                            frame = frame.copy()
                            frame.index = frame.index.rename(cand)
                        frame = frame.reset_index()
        cols = [str(c) for c in (headers if headers is not None else list(frame.columns))]
        rows = [list(r) for r in frame.itertuples(index=False, name=None)]
        return cols, rows
    # Column-oriented dict of sequences (supports int/str keys, lists, tuples, ranges, Series, ndarrays;
    # uses list(val) rather than val.tolist() so numpy datetime64/timedelta64 arrays keep scalar types, M1).
    if isinstance(data, dict):
        raw_keys = list(headers) if headers is not None else list(data.keys())
        str_map = {str(k): k for k in data}
        cols = [str(k) for k in raw_keys]
        col_vals: list[list[Any]] = []
        for k in raw_keys:
            val = data[k] if k in data else data.get(str_map.get(str(k)))
            if isinstance(val, Iterable) and not isinstance(val, (str, bytes, bytearray, dict)):
                col_vals.append(list(val))
            else:
                col_vals.append([val])
        n_rows = max((len(v) for v in col_vals), default=0)
        rows = [[col_vals[j][i] if i < len(col_vals[j]) else None for j in range(len(cols))] for i in range(n_rows)]
        return cols, rows
    seq = list(data) if data is not None else []
    if not seq:
        return list(headers or []), []
    if isinstance(seq[0], dict):
        cols = list(headers) if headers is not None else list(dict.fromkeys(k for d in seq for k in d))
        rows = [[d.get(c) for c in cols] for d in seq]
        return [str(c) for c in cols], rows
    rows = [list(r) for r in seq]
    cols = [str(h) for h in headers] if headers is not None else [f"Col {i + 1}" for i in range(len(rows[0]))]
    return cols, rows


# ---------------------------------------------------------------- Schema & Data Helpers


CSV_SAMPLE_CHARS = 65_536  # read to tell what separates the fields
# 4.5 or 1,250.75: the dot is the decimal mark (1.250 could be either); 4,5 or 1.250,75: the comma is.
_DOT_DECIMAL_RE = re.compile(r"[-+]?(?:\d+\.(?:\d{1,2}|\d{4,})|0\.\d+|\d{1,3}(?:,\d{3})+\.\d+)")
_COMMA_DECIMAL_RE = re.compile(r"[-+]?(?:\d+,(?:\d{1,2}|\d{4,})|0,\d+|\d{1,3}(?:\.\d{3})+,\d+)")


def csv_separator(sample: str) -> str:
    """What stands between a CSV's fields: ";" when only that cuts its first rows evenly, as Excel saves them where the
    decimal mark is a comma, and "," otherwise. The edge's upload reader decides the same way."""

    def even(separator: str) -> bool:
        reader = csv.reader(io.StringIO(sample, newline=""), delimiter=separator)
        try:
            rows = list(itertools.islice((r for r in reader if any(c.strip() for c in r)), 21))
        except csv.Error:
            return False
        if len(rows) < 21 and len(sample) >= CSV_SAMPLE_CHARS:
            rows = rows[:-1]  # the sample ends partway through this one
        rows = rows[:20]
        return len(rows) > 1 and len(rows[0]) > 1 and all(len(r) == len(rows[0]) for r in rows)

    return ";" if even(";") and not even(",") and not even("\t") else ","


def _csv_options(path: str, kwargs: dict[str, Any]) -> None:
    """Tell pandas about a CSV saved with semicolons, unless the caller already said how to read it."""
    if {"sep", "delimiter", "dialect"} & kwargs.keys() or not os.path.isfile(path):
        return
    encoding = kwargs.get("encoding") or "utf-8-sig"
    with open(path, encoding=encoding, errors="replace", newline="") as fh:
        sample = fh.read(CSV_SAMPLE_CHARS)
    if csv_separator(sample) != ";":
        return
    kwargs["sep"] = ";"
    # Such files nearly always write 1.250 for 1250, which must not be read as 1.25.
    cells = [c.strip().strip('"') for c in re.split(r"[;\r\n]", sample)]
    dots = any(map(_DOT_DECIMAL_RE.fullmatch, cells)) and not any(map(_COMMA_DECIMAL_RE.fullmatch, cells))
    if not dots and kwargs.get("thousands") != ",":
        kwargs.setdefault("decimal", ",")


def load_table(path: str, sheet: int | str | None = 0, **kwargs: Any) -> Any:
    """Load CSV, TSV, Excel (.xlsx/.xlsm), Parquet, or JSON into a pandas DataFrame with stripped, unique column names."""
    import pandas as pd

    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        _csv_options(path, kwargs)
        df = pd.read_csv(path, **kwargs)
    elif ext == ".tsv":
        kwargs.setdefault("sep", "\t")
        df = pd.read_csv(path, **kwargs)
    elif ext in (".xlsx", ".xlsm", ".xls", ".xlsb"):
        if "sheet_name" not in kwargs:
            kwargs["sheet_name"] = 0 if sheet is None else sheet
        df = pd.read_excel(path, **kwargs)
        if isinstance(df, dict):
            df = next(iter(df.values()), pd.DataFrame())
    elif ext == ".parquet":
        df = pd.read_parquet(path, **kwargs)
    elif ext == ".json":
        with open(path, encoding="utf-8") as fh:
            raw = json.load(fh)
        if isinstance(raw, list):
            df = pd.DataFrame(raw)
        elif isinstance(raw, dict):
            # Prefer first list-of-dicts field if top-level is a wrapper object.
            list_val = next((v for v in raw.values() if isinstance(v, list) and v and isinstance(v[0], dict)), None)
            df = pd.DataFrame(list_val if list_val is not None else [raw])
        else:
            df = pd.DataFrame({"value": [raw]})
    else:
        raise ValueError(f"Unsupported table format: {path}")
    df.columns = _dedupe_columns(list(df.columns))
    return df


def inspect_files(paths: str | list[str] | None = None, *, max_rows: int = 2) -> dict[str, Any]:
    """Inspect all tabular/document files in ``data/`` (or ``paths``) in one concise printout to avoid exploratory loops."""
    if paths is None:
        found = sorted(
            p
            for p in glob.glob("data/**/*", recursive=True)
            if os.path.isfile(p) and not os.path.basename(p).startswith(".")
        )
    elif isinstance(paths, str):
        found = [paths]
    else:
        found = list(paths)

    summary: dict[str, Any] = {}
    if not found:
        print("No files found in data/.")
        return summary

    for p in found:
        ext = os.path.splitext(p)[1].lower()
        size_kb = round(os.path.getsize(p) / 1024.0, 1) if os.path.exists(p) else 0.0
        info: dict[str, Any] = {"size_kb": size_kb, "ext": ext}
        try:
            if ext in (".xlsx", ".xlsm", ".xls", ".xlsb"):
                import pandas as pd

                xl = pd.ExcelFile(p)
                sheets_info: dict[str, Any] = {}
                print(f"=== {p} ({size_kb} KB, {len(xl.sheet_names)} sheets) ===")
                for sname in xl.sheet_names[:20]:
                    df = xl.parse(sname, nrows=max(max_rows + 8, 12))
                    df.columns = _dedupe_columns(list(df.columns))
                    cols = [f"{c}:{df.dtypes.iloc[i]}" for i, c in enumerate(df.columns[:25])]
                    sheets_info[sname] = {"cols": list(df.columns), "preview_rows": len(df)}
                    print(f"  [{sname}] cols({len(df.columns)}): {', '.join(cols)}")
                    if max_rows > 0 and len(df) > 0:
                        shown = 0
                        for row in df.to_dict(orient="records"):
                            compact = {str(k).strip(): v for k, v in list(row.items())[:8] if str(v) != "nan"}
                            if not compact:
                                continue
                            print(f"    sample: {compact}")
                            shown += 1
                            if shown >= max(max_rows, 3):
                                break
                info["sheets"] = sheets_info
            elif ext in (".csv", ".tsv", ".parquet"):
                df = load_table(p)
                cols = [f"{c}:{df.dtypes.iloc[i]}" for i, c in enumerate(df.columns[:25])]
                info["shape"] = list(df.shape)
                info["cols"] = list(df.columns)
                print(f"=== {p} ({size_kb} KB, {df.shape[0]}x{df.shape[1]}) ===")
                print(f"  cols: {', '.join(cols)}")
                if max_rows > 0 and len(df) > 0:
                    for row in df.head(max_rows).to_dict(orient="records"):
                        compact = {k: v for k, v in list(row.items())[:8] if str(v) != "nan"}
                        print(f"  sample: {compact}")
            elif ext == ".json":
                with open(p, encoding="utf-8") as fh:
                    raw = json.load(fh)
                kind = f"list[{len(raw)}]" if isinstance(raw, list) else f"dict({list(raw.keys())[:10]})"
                info["structure"] = kind
                print(f"=== {p} ({size_kb} KB, JSON {kind}) ===")
            else:
                print(f"=== {p} ({size_kb} KB) ===")
        except Exception as exc:  # noqa: BLE001
            info["error"] = str(exc)
            print(f"=== {p} ({size_kb} KB) — inspect error: {exc} ===")
        summary[p] = info
    return summary


# ---------------------------------------------------------------- Excel Report Builder


class ExcelReport:
    """High-level styled Excel workbook builder over ``openpyxl`` with formulas, formats, KPIs, and autofit."""

    def __init__(self, title: str = "", subtitle: str = "", *, palette: str = "navy", font: str = "Calibri") -> None:
        from openpyxl import Workbook

        self.wb = Workbook()
        self._has_default = True
        self.title = title
        self.subtitle = subtitle
        self.font_name = font
        self.theme = _THEMES.get(palette, _THEMES["navy"])
        self._cursors: dict[str, int] = {}
        self._autofitted: set[str] = set()
        self._sheet_aliases: dict[str, str] = {}
        self._da_cells: set[tuple[Any, str]] = set()

    def _styles(self) -> dict[str, Any]:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

        t = self.theme
        thin = Side(style="thin", color=t["border"])
        med_primary = Side(style="medium", color=t["primary"])
        double_primary = Side(style="double", color=t["primary"])
        return {
            "title_font": Font(name=self.font_name, size=15, bold=True, color=t["primary"]),
            "subtitle_font": Font(name=self.font_name, size=10, italic=True, color=t["muted"]),
            "section_font": Font(name=self.font_name, size=11, bold=True, color=t["primary"]),
            "header_font": Font(name=self.font_name, size=10, bold=True, color=t["header_fg"]),
            "header_fill": PatternFill("solid", fgColor=t["primary"]),
            "body_font": Font(name=self.font_name, size=10, color=t["text"]),
            "total_font": Font(name=self.font_name, size=10, bold=True, color=t["text"]),
            "note_font": Font(name=self.font_name, size=9, italic=True, color=t["muted"]),
            "kpi_label_font": Font(name=self.font_name, size=9, bold=True, color=t["muted"]),
            "kpi_val_font": Font(name=self.font_name, size=13, bold=True, color=t["primary"]),
            "zebra_fill": PatternFill("solid", fgColor=t["zebra"]),
            "total_fill": PatternFill("solid", fgColor=t["total_bg"]),
            "kpi_fill": PatternFill("solid", fgColor=t["kpi_bg"]),
            "body_border": Border(bottom=thin),
            "header_border": Border(bottom=med_primary),
            "total_border": Border(top=thin, bottom=double_primary),
            "kpi_border": Border(left=thin, right=thin, top=thin, bottom=thin),
            "align_left": Alignment(horizontal="left", vertical="center"),
            "align_right": Alignment(horizontal="right", vertical="center"),
            "align_center": Alignment(horizontal="center", vertical="center", wrap_text=True),
        }

    def add_sheet(
        self,
        name: str,
        *,
        title: str | None = None,
        subtitle: str | None = None,
        freeze: str | None = None,
        gridlines: bool = False,
    ):
        if self._has_default:
            ws = self.wb.active
            ws.title = _clean_sheet_name(name)
            self._has_default = False
        else:
            ws = self.wb.create_sheet(title=_unique_sheet_name(name, self.wb.sheetnames))
        self._sheet_aliases[str(name)] = ws.title
        self._sheet_aliases[str(name).lower()] = ws.title
        self._sheet_aliases[ws.title.lower()] = ws.title
        ws.views.sheetView[0].showGridLines = gridlines
        st = self._styles()
        row = 1
        eff_title = self.title if title is None else title
        eff_sub = self.subtitle if subtitle is None else subtitle
        if eff_title:
            c = _assign_cell(ws, row, 1, eff_title)
            c.font = st["title_font"]
            ws.row_dimensions[row].height = 24
            row += 1
        if eff_sub:
            c = _assign_cell(ws, row, 1, eff_sub)
            c.font = st["subtitle_font"]
            ws.row_dimensions[row].height = 17
            row += 1
        if row > 1:
            row += 1
        self._cursors[ws.title] = row
        if freeze:
            ws.freeze_panes = freeze
        return ws

    def _ws(self, sheet: Any):
        if isinstance(sheet, str):
            raw = str(sheet)
            raw_low = raw.lower()
            # 1. Exact / case-insensitive requested-name alias map (M-2: prevents colliding >31-char names
            # from writing onto an earlier truncated sheet!).
            alias_target = self._sheet_aliases.get(raw) or self._sheet_aliases.get(raw_low)
            if alias_target and alias_target in self.wb.sheetnames:
                if self._has_default and alias_target == self.wb.active.title:
                    self._has_default = False
                return self.wb[alias_target]
            # 2. Exact / case-insensitive match against existing workbook sheet titles.
            for existing in self.wb.sheetnames:
                if existing.lower() == raw_low:
                    if self._has_default and existing == self.wb.active.title:
                        self._has_default = False
                    return self.wb[existing]
            # 3. Cleaned-name match ONLY for non-truncated names (<= 31 chars), e.g. "P/L" -> "P L".
            if len(raw.strip()) <= 31:
                clean_low = _clean_sheet_name(raw).lower()
                for existing in self.wb.sheetnames:
                    if existing.lower() == clean_low:
                        if self._has_default and existing == self.wb.active.title:
                            self._has_default = False
                        return self.wb[existing]
            return self.add_sheet(sheet)
        if self._has_default and sheet is self.wb.active:
            self._has_default = False
        return sheet

    def add_kpis(
        self,
        sheet: Any,
        items: list[tuple[Any, ...]],
        *,
        start_row: int | None = None,
        start_col: int = 1,
    ) -> int:
        """Write a clean horizontal KPI card row: ``[(label, value), (label, value, fmt), ...]``."""
        ws = self._ws(sheet)
        st = self._styles()
        r = start_row if start_row is not None else self._cursors.get(ws.title, 1)
        ws.row_dimensions[r].height = 18
        ws.row_dimensions[r + 1].height = 24
        for idx, item in enumerate(items):
            label = item[0]
            val = item[1]
            fmt = item[2] if len(item) > 2 else None
            col = start_col + idx
            lc = _assign_cell(ws, r, col, str(label))
            lc.font = st["kpi_label_font"]
            lc.fill = st["kpi_fill"]
            lc.alignment = st["align_center"]
            lc.border = st["kpi_border"]

            vc = _assign_cell(ws, r + 1, col, val, allow_formula=isinstance(val, Formula), da_cells=self._da_cells)
            vc.font = st["kpi_val_font"]
            vc.fill = st["kpi_fill"]
            vc.alignment = st["align_center"]
            vc.border = st["kpi_border"]
            nf = _excel_fmt(fmt)
            if nf:
                vc.number_format = nf
        self._cursors[ws.title] = max(self._cursors.get(ws.title, 1), r + 3)
        return r + 1

    def add_table(
        self,
        sheet: Any,
        data: Any,
        *,
        headers: list[str] | None = None,
        title: str | None = None,
        start_row: int | None = None,
        start_col: int = 1,
        formats: dict[str | int, str] | None = None,
        formulas: dict[str | int, str] | None = None,
        total_row: bool | list[str | int] = False,
        total_formulas: dict[str | int, str] | None = None,
        total_label: str = "Total",
        zebra: bool = True,
        freeze_header: bool = False,
    ) -> tuple[int, int]:
        """Write a styled table with number formats, optional row formulas (``{r}`` / ``{r-1}`` template), and live ``=SUM`` totals.

        Formula columns default to ``=SUM(...)`` on the Total row (preventing ``SUM(qty)*SUM(price)`` errors); ratio
        formats (``%``, ``x``, ``bps``) or columns opted in via ``total_formulas`` reuse the row formula or a custom formula.
        ``total_row=True`` leaves out columns that don't add up, such as Year or a multiple; name the columns to choose yourself.
        Returns ``(header_row, last_row)`` so subsequent formulas or notes can reference exact Excel row numbers.
        """
        from openpyxl.utils import get_column_letter

        ws = self._ws(sheet)
        st = self._styles()
        cols, rows = _tabularize(data, headers)
        r = start_row if start_row is not None else self._cursors.get(ws.title, 1)

        if title:
            tc = _assign_cell(ws, r, start_col, title)
            tc.font = st["section_font"]
            ws.row_dimensions[r].height = 20
            r += 1

        header_row = r
        ws.row_dimensions[header_row].height = 24
        for j, h in enumerate(cols):
            c = _assign_cell(ws, header_row, start_col + j, h)
            c.font = st["header_font"]
            c.fill = st["header_fill"]
            c.alignment = st["align_center"]
            c.border = st["header_border"]
        if freeze_header:
            ws.freeze_panes = ws.cell(row=header_row + 1, column=start_col + 1).coordinate

        fmt_map = formats or {}
        formula_map = formulas or {}

        def _lookup(mapping: dict[str | int, str], j: int, col_name: str) -> str | None:
            if col_name in mapping:
                return mapping[col_name]
            if j in mapping:
                return mapping[j]
            return None

        data_start = header_row + 1
        numeric_cols: set[int] = set()
        col_numbers: dict[int, list[float]] = {}

        for i, row_vals in enumerate(rows):
            cur_r = data_start + i
            ws.row_dimensions[cur_r].height = 19
            is_zebra = zebra and (i % 2 == 1)
            for j, col_name in enumerate(cols):
                tmpl = _lookup(formula_map, j, col_name)
                if tmpl is not None:
                    expr = _render_row_formula(tmpl, cur_r)
                    raw_val: Any = Formula(expr)
                    is_num = True
                else:
                    raw_val = row_vals[j] if j < len(row_vals) else None
                    is_num = _is_numeric(raw_val)
                    if is_num:
                        col_numbers.setdefault(j, []).append(float(raw_val))
                if is_num:
                    numeric_cols.add(j)
                cell = _assign_cell(
                    ws,
                    cur_r,
                    start_col + j,
                    raw_val,
                    allow_formula=isinstance(raw_val, Formula),
                    da_cells=self._da_cells,
                )
                cell.font = st["body_font"]
                cell.border = st["body_border"]
                cell.alignment = st["align_right"] if is_num else st["align_left"]
                if is_zebra:
                    cell.fill = st["zebra_fill"]
                nf = _excel_fmt(_lookup(fmt_map, j, col_name))
                if nf:
                    cell.number_format = nf

        last_row = data_start + len(rows) - 1 if rows else header_row

        if total_row and rows:
            tot_r = last_row + 1
            ws.row_dimensions[tot_r].height = 21
            explicit_sum = set(total_row) if isinstance(total_row, (list, tuple, set)) else None
            tot_formula_map = total_formulas or {}

            # Pass 1: determine which columns get explicit overrides or =SUM totals so dependent ratio formulas
            # know whether every column they reference actually has a populated total cell (M-C).
            planned_total_expr: dict[int, str] = {}
            totalled_letters: set[str] = set()
            for j, col_name in enumerate(cols):
                if j == 0:
                    continue
                col_let = get_column_letter(start_col + j)
                fmt_spec = _lookup(fmt_map, j, col_name)
                tmpl = _lookup(formula_map, j, col_name)
                tot_override = _lookup(tot_formula_map, j, col_name)
                is_ratio = _is_ratio_format(fmt_spec)
                if tot_override is not None:
                    expr = _render_row_formula(tmpl, tot_r) if (tot_override == "row" and tmpl) else _render_row_formula(tot_override, tot_r)
                    planned_total_expr[j] = Formula(expr).expr
                    totalled_letters.add(col_let)
                elif explicit_sum is not None:
                    if col_name in explicit_sum or j in explicit_sum:
                        planned_total_expr[j] = f"=SUM({col_let}{data_start}:{col_let}{last_row})"
                        totalled_letters.add(col_let)
                elif (j in numeric_cols) and not is_ratio and adds_up(
                    col_name, col_numbers.get(j, []), money="$" in (fmt_spec or "")
                ):
                    planned_total_expr[j] = f"=SUM({col_let}{data_start}:{col_let}{last_row})"
                    totalled_letters.add(col_let)

            # Pass 2: reuse ratio row formulas ONLY when total_row is not an explicit subset, the template has NO
            # row offset ({r-1}/{r+1}), and every referenced column in {r} has a populated total cell.
            if explicit_sum is None:
                for _ in range(len(cols)):
                    progressed = False
                    for j, col_name in enumerate(cols):
                        if j == 0 or j in planned_total_expr:
                            continue
                        fmt_spec = _lookup(fmt_map, j, col_name)
                        tmpl = _lookup(formula_map, j, col_name)
                        if not tmpl or not _is_ratio_format(fmt_spec):
                            continue
                        if any(m.group(1) for m in _ROW_TMPL_RE.finditer(tmpl)) or "!" in tmpl:
                            continue
                        ref_cols = {m.group(1).upper() for m in _CELL_COL_TMPL_RE.finditer(tmpl)}
                        if ref_cols and not (ref_cols <= totalled_letters):
                            continue
                        planned_total_expr[j] = Formula(_render_row_formula(tmpl, tot_r)).expr
                        totalled_letters.add(get_column_letter(start_col + j))
                        progressed = True
                    if not progressed:
                        break

            for j, col_name in enumerate(cols):
                col_idx = start_col + j
                cell = ws.cell(row=tot_r, column=col_idx)
                cell.font = st["total_font"]
                cell.fill = st["total_fill"]
                cell.border = st["total_border"]
                if j == 0:
                    cell = _assign_cell(ws, tot_r, col_idx, total_label)
                    cell.font = st["total_font"]
                    cell.fill = st["total_fill"]
                    cell.border = st["total_border"]
                    cell.alignment = st["align_left"]
                else:
                    if j in planned_total_expr:
                        cell = _assign_cell(
                            ws, tot_r, col_idx, planned_total_expr[j], allow_formula=True, da_cells=self._da_cells
                        )
                        cell.font = st["total_font"]
                        cell.fill = st["total_fill"]
                        cell.border = st["total_border"]
                    cell.alignment = st["align_right"]
                    nf = _excel_fmt(_lookup(fmt_map, j, col_name))
                    if nf:
                        cell.number_format = nf
            last_row = tot_r

        self._cursors[ws.title] = max(self._cursors.get(ws.title, 1), last_row + 2)
        return header_row, last_row

    def add_note(self, sheet: Any, text: str, *, start_row: int | None = None, start_col: int = 1) -> int:
        ws = self._ws(sheet)
        st = self._styles()
        r = start_row if start_row is not None else self._cursors.get(ws.title, 1)
        c = _assign_cell(ws, r, start_col, text)
        c.font = st["note_font"]
        self._cursors[ws.title] = max(self._cursors.get(ws.title, 1), r + 2)
        return r

    def add_chart_image(
        self,
        sheet: Any,
        image_path: str,
        *,
        anchor: str | None = None,
        width: int | None = None,
        height: int | None = None,
    ) -> None:
        from openpyxl.drawing.image import Image as XLImage

        ws = self._ws(sheet)
        img = XLImage(image_path)
        if width is not None:
            img.width = width
        if height is not None:
            img.height = height
        pos = anchor or f"A{self._cursors.get(ws.title, 1)}"
        ws.add_image(img, pos)
        if anchor is None:
            px_h = float(getattr(img, "height", 0) or 360)
            row_span = max(12, math.ceil(px_h / 20.0) + 2)
            cur = self._cursors.get(ws.title, 1)
            self._cursors[ws.title] = max(cur, cur + row_span)

    def autofit(self, sheet: Any | None = None, *, min_width: int = 10, max_width: int = 42) -> None:
        from openpyxl.utils import get_column_letter

        targets = [self._ws(sheet)] if sheet is not None else list(self.wb.worksheets)
        for ws in targets:
            for col_cells in ws.columns:
                max_len = min_width
                col_idx = col_cells[0].column
                for cell in col_cells:
                    val = cell.value
                    if val is None:
                        continue
                    f_text = getattr(val, "text", None)
                    if (isinstance(val, str) and val.startswith("=")) or (isinstance(f_text, str) and f_text.startswith("=")):
                        length = 12
                    else:
                        s = str(val)
                        length = max((len(line) for line in s.splitlines()), default=0)
                    max_len = max(max_len, length)
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max_width, max(min_width, max_len + 3))
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            self._autofitted.add(ws.title)

    def save(self, path: str) -> str:
        for ws in self.wb.worksheets:
            if ws.title not in self._autofitted:
                self.autofit(ws)
        parent = os.path.dirname(path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        self.wb.save(path)
        if self._da_cells:
            _inject_dynamic_array_metadata(path, {(ws.title, coord) for ws, coord in self._da_cells})
        return path


def write_excel(
    path: str,
    sheets: dict[str, Any],
    *,
    title: str = "",
    subtitle: str = "",
    formats: dict[str | int, str] | None = None,
    total_row: bool = False,
    palette: str = "navy",
) -> str:
    """One-call styled multi-sheet Excel export.

    Each value in ``sheets`` may be a DataFrame / list-of-dicts / list-of-lists, or a dict of kwargs for ``add_table``
    (``{"data": df, "formats": {...}, "total_row": True, "title": "...", "kpis": [...], "note": "..."}``).
    """
    rep = ExcelReport(title=title, subtitle=subtitle, palette=palette)
    for name, spec in sheets.items():
        if isinstance(spec, dict) and "data" in spec:
            ws = rep.add_sheet(name, title=spec.get("sheet_title", title or name), subtitle=spec.get("subtitle", subtitle))
            if spec.get("kpis"):
                rep.add_kpis(ws, spec["kpis"])
            rep.add_table(
                ws,
                spec["data"],
                headers=spec.get("headers"),
                title=spec.get("title"),
                formats=spec.get("formats", formats),
                formulas=spec.get("formulas"),
                total_row=spec.get("total_row", total_row),
                total_formulas=spec.get("total_formulas"),
                total_label=spec.get("total_label", "Total"),
            )
            if spec.get("note"):
                rep.add_note(ws, spec["note"])
        else:
            ws = rep.add_sheet(name, title=title or name, subtitle=subtitle)
            rep.add_table(ws, spec, formats=formats, total_row=total_row)
    return rep.save(path)


# ---------------------------------------------------------------- Matplotlib Chart Helpers


def _fmt_currency(val: float, decimals: int, suffix: str = "") -> str:
    sign = "-" if val < 0 else ""
    return f"{sign}${abs(val):,.{decimals}f}{suffix}"


def _fmt_num(val: float, fmt: str | None, *, pct_fraction: bool = True) -> str:
    """Format a chart label value. ``fmt='%'`` / ``'%0'`` always treat inputs as fractions (matching Excel ``0.0%``);
    use ``fmt='%pts'`` / ``'%pts0'`` or ``pct_fraction=False`` for already-multiplied percentage points."""
    if fmt is None:
        if abs(val) >= 1000:
            return f"{val:,.0f}"
        if abs(val) >= 10:
            return f"{val:,.1f}"
        return f"{val:,.2f}"
    if fmt == "$M":
        return _fmt_currency(val, 1, "M")
    if fmt == "$K":
        return _fmt_currency(val, 1, "K")
    if fmt == "$B":
        return _fmt_currency(val, 2, "B")
    if fmt in ("$", "$0"):
        return _fmt_currency(val, 0)
    if fmt == "$2":
        return _fmt_currency(val, 2)
    if fmt == "%":
        return f"{val * 100:.1f}%" if pct_fraction else f"{val:.1f}%"
    if fmt == "%0":
        return f"{val * 100:.0f}%" if pct_fraction else f"{val:.0f}%"
    if fmt == "%2":
        return f"{val * 100:.2f}%" if pct_fraction else f"{val:.2f}%"
    if fmt == "%pts":
        return f"{val:.1f}%"
    if fmt == "%pts0":
        return f"{val:.0f}%"
    if fmt == "x":
        return f"{val:.1f}x"
    if fmt == "x2":
        return f"{val:.2f}x"
    if fmt == "bps":
        return f"{val:,.0f} bps"
    if fmt == "int":
        return f"{val:,.0f}"
    if fmt == "dec":
        return f"{val:,.2f}"
    if fmt == "dec1":
        return f"{val:,.1f}"
    try:
        return format(val, fmt)
    except Exception:  # noqa: BLE001
        return f"{val:,.1f}"


def chart_style() -> None:
    """Apply clean institutional matplotlib styling (no top/right spines, crisp light grid, readable typography)."""
    import matplotlib as mpl

    mpl.rcParams.update(
        {
            "figure.facecolor": "#FFFFFF",
            "axes.facecolor": "#FFFFFF",
            "axes.edgecolor": "#CBD5E1",
            "axes.linewidth": 0.8,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "axes.grid": True,
            "axes.grid.axis": "y",
            "grid.color": "#E2E8F0",
            "grid.linewidth": 0.7,
            "grid.linestyle": "-",
            "axes.axisbelow": True,
            "axes.titlesize": 13,
            "axes.titleweight": "bold",
            "axes.titlepad": 12,
            "axes.labelsize": 10,
            "axes.labelcolor": "#334155",
            "xtick.color": "#475569",
            "ytick.color": "#475569",
            "xtick.labelsize": 9.5,
            "ytick.labelsize": 9.5,
            "legend.frameon": False,
            "legend.fontsize": 9.5,
            "font.sans-serif": ["DejaVu Sans", "Arial", "Helvetica"],
            "figure.dpi": 160,
            "text.parse_math": False,
        }
    )


def save_fig(fig: Any, path: str, *, source: str = "", dpi: int = 160) -> str:
    """Apply tight layout, optional source footer, save PNG, and close the figure cleanly."""
    import matplotlib.pyplot as plt

    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    if source:
        fig.text(0.01, 0.01, f"Source: {source}", fontsize=8, color="#64748B", style="italic")
        fig.tight_layout(rect=(0, 0.04, 1, 1))
    else:
        fig.tight_layout()
    fig.savefig(path, dpi=dpi, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    return path


def _normalize_series(series: Any) -> list[tuple[str, list[float]]]:
    if isinstance(series, dict):
        return [(str(k), [float(v) for v in vals]) for k, vals in series.items()]
    return [("Value", [float(v) for v in series])]


def save_bar(
    path: str,
    labels: list[Any],
    series: Any,
    *,
    title: str = "",
    subtitle: str = "",
    ylabel: str = "",
    fmt: str | None = None,
    pct_fraction: bool = True,
    stacked: bool = False,
    horizontal: bool = False,
    show_values: bool = True,
    figsize: tuple[float, float] = (9.0, 4.8),
    source: str = "",
) -> str:
    """Render and save a clean single, grouped, stacked, or horizontal bar chart."""
    import matplotlib.pyplot as plt
    import numpy as np

    chart_style()
    pairs = _normalize_series(series)
    x_labels = [str(x) for x in labels]
    n = len(x_labels)
    pos = np.arange(n)

    fig, ax = plt.subplots(figsize=figsize)
    if horizontal:
        ax.grid(axis="x")
        ax.grid(axis="y", visible=False)
    k = len(pairs)
    width = 0.62 if (stacked or k == 1) else min(0.78 / k, 0.34)
    bottom_pos = np.zeros(n)
    bottom_neg = np.zeros(n)

    for idx, (name, vals) in enumerate(pairs):
        arr = np.array(vals, dtype=float)
        color = PALETTE[idx % len(PALETTE)]
        if stacked:
            base = np.where(arr >= 0, bottom_pos, bottom_neg)
            bars = ax.barh(pos, arr, height=width, left=base, label=name, color=color) if horizontal else ax.bar(
                pos, arr, width=width, bottom=base, label=name, color=color
            )
            bottom_pos = np.where(arr >= 0, bottom_pos + arr, bottom_pos)
            bottom_neg = np.where(arr < 0, bottom_neg + arr, bottom_neg)
        else:
            offset = (idx - (k - 1) / 2.0) * width
            bars = ax.barh(pos + offset, arr, height=width * 0.92, label=name, color=color) if horizontal else ax.bar(
                pos + offset, arr, width=width * 0.92, label=name, color=color
            )
        if show_values and not stacked and k <= 3 and n <= 12:
            for bar, v in zip(bars, arr, strict=False):
                lbl = _fmt_num(float(v), fmt, pct_fraction=pct_fraction)
                if horizontal:
                    ax.text(
                        bar.get_width(),
                        bar.get_y() + bar.get_height() / 2,
                        f" {lbl}",
                        va="center",
                        ha="left" if v >= 0 else "right",
                        fontsize=8.5,
                        color="#334155",
                    )
                else:
                    ax.text(
                        bar.get_x() + bar.get_width() / 2,
                        bar.get_height(),
                        lbl,
                        va="bottom" if v >= 0 else "top",
                        ha="center",
                        fontsize=8.5,
                        color="#334155",
                    )

    if horizontal:
        ax.set_yticks(pos)
        ax.set_yticklabels(x_labels)
        if ylabel:
            ax.set_xlabel(ylabel)
    else:
        ax.set_xticks(pos)
        ax.set_xticklabels(x_labels, rotation=20 if n > 7 else 0, ha="right" if n > 7 else "center")
        if ylabel:
            ax.set_ylabel(ylabel)
    if title:
        ax.set_title(title, loc="left", color="#0F172A", pad=18 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color="#64748B")
    if k > 1:
        ax.legend(loc="upper right", ncol=min(k, 4))
    return save_fig(fig, path, source=source)


def save_line(
    path: str,
    labels: list[Any],
    series: Any,
    *,
    title: str = "",
    subtitle: str = "",
    ylabel: str = "",
    fmt: str | None = None,
    pct_fraction: bool = True,
    area: bool = False,
    figsize: tuple[float, float] = (9.0, 4.8),
    source: str = "",
) -> str:
    """Render and save a clean multi-series line or area chart."""
    import matplotlib.pyplot as plt

    chart_style()
    pairs = _normalize_series(series)
    x_labels = [str(x) for x in labels]
    xs = list(range(len(x_labels)))

    fig, ax = plt.subplots(figsize=figsize)
    for idx, (name, vals) in enumerate(pairs):
        color = PALETTE[idx % len(PALETTE)]
        ax.plot(xs, vals, marker="o" if len(xs) <= 18 else None, linewidth=2.2, markersize=4.5, label=name, color=color)
        if area:
            ax.fill_between(xs, vals, alpha=0.12, color=color)
        if vals and len(pairs) <= 4:
            ax.annotate(
                _fmt_num(vals[-1], fmt, pct_fraction=pct_fraction),
                (xs[-1], vals[-1]),
                textcoords="offset points",
                xytext=(6, 0),
                va="center",
                fontsize=8.5,
                fontweight="bold",
                color=color,
            )

    step = max(1, len(x_labels) // 10)
    ax.set_xticks(xs[::step])
    ax.set_xticklabels(x_labels[::step], rotation=20 if len(x_labels) > 8 else 0, ha="right" if len(x_labels) > 8 else "center")
    if ylabel:
        ax.set_ylabel(ylabel)
    if title:
        ax.set_title(title, loc="left", color="#0F172A", pad=18 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color="#64748B")
    if len(pairs) > 1:
        ax.legend(loc="upper left", ncol=min(len(pairs), 4))
    return save_fig(fig, path, source=source)


_TOTAL_LABEL = re.compile(r"(sub-?total|total|ending)|(net|final|closing|close|end)$", re.IGNORECASE)
_END_LABEL = re.compile(r"(net|final|closing|close|end|exit|pro[ -]?forma)\b", re.IGNORECASE)
_MONTH = (
    r"\b(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sept?(ember)?|oct(ober)?|nov(ember)?|dec(ember)?)"
    r"(?![a-z])"
)
_LEVEL_LABEL = re.compile(
    r"\b(ebit(da)?|profit|income|earnings|revenue|margin|nav|aum|balance|leverage|value|position|adjusted|[ln]tm|ttm|run[ -]?rate)\b"
    r"|\b(19|20)\d\d|\b[fc]ye? ?'?\d|\b[qh][1-4]\b|\b[1-4][qh] ?'?\d|" + _MONTH + r"[ '-]*\d\d",
    re.IGNORECASE,
)
_CHANGE_LABEL = re.compile(
    r"^[+\-−–Δ]|\b(change|growth|increase|decrease|decline|impact|effect|movement)\b", re.IGNORECASE
)


def _decimals(v: float) -> int:
    return next((d for d in range(6) if abs(v - round(v, d)) <= 1e-9 * max(1.0, abs(v))), 6)


def _label_kind(label: str) -> str:
    """What a label is about, without its dates or that it opens: the same for FY23 and FY24E, or Opening debt and Debt."""
    text = re.sub(_MONTH, "month", label.lower())
    return re.sub(r"\d+[aefpb]?\b|\b(opening|starting|start|beginning|initial)\b|[\W\d_]", "", text)


def waterfall_totals(labels: list[str], values: list[float], marks: list[bool | None] | None = None) -> set[int]:
    """Which bars of a waterfall are totals, drawn from zero, when nobody said: the first, which opens it, and any later
    one that comes last and is called a total, or that the bars before it add up to, but for rounding, and whose name fits.

    A last bar named as a level (FY24, NAV), or like the first one, may be 5% off: parts are rounded one by one. With
    another name, only a figure of three digits or more counts: 5, 3 and 8 may well be three changes. Q3 after Q2 is one
    more period and no level. ``marks`` decides for the bars where it has True or False. The web app follows the same
    rules for the bars after the first: `waterfallTotals` in conclave-edge's chart-spec.ts.
    """
    totals: set[int] = set()
    running, places = 0.0, 0
    kinds = [_label_kind(str(label)) for label in labels] + [""] * (len(values) - len(labels))
    for i, value in enumerate(values):
        last = i == len(values) - 1
        label = str(labels[i]).strip() if i < len(labels) else ""
        places = max(places, _decimals(value))
        named, is_end = bool(_TOTAL_LABEL.match(label)), bool(_END_LABEL.match(label))
        no_level = bool(_CHANGE_LABEL.search(label)) or (i > 0 and kinds[i] == kinds[i - 1])
        is_level = not no_level and (bool(_LEVEL_LABEL.search(label)) or (last and kinds[i] != "" and kinds[i] == kinds[0]))
        rounding = min(0.5 * 10**-places * (i + 1), (0.05 if is_end else 0.005) * abs(value))
        if last and (is_end or is_level):
            rounding = 0.05 * abs(running)
        total = i == 0 or (named and last)
        if not total and i > 1 and value and abs(value - running) <= rounding + 1e-9 * abs(value):
            digits = len(f"{abs(value) * 10**places:.0f}".rstrip("0"))
            total = named or is_end or is_level or (not no_level and digits > 2)
        if marks and i < len(marks) and marks[i] is not None:
            total = bool(marks[i])
        if total:
            totals.add(i)
        running = value if total else running + value
    return totals


def save_waterfall(
    path: str,
    labels: list[str],
    values: list[float],
    *,
    totals: set[int] | list[int] | None = None,
    title: str = "",
    subtitle: str = "",
    ylabel: str = "",
    fmt: str | None = None,
    pct_fraction: bool = True,
    figsize: tuple[float, float] = (9.2, 4.8),
    source: str = "",
) -> str:
    """Render and save an institutional financial bridge / waterfall chart.

    ``totals`` says which bars are totals, drawn from zero, by index: ``[0, -1]`` for an opening and a closing figure,
    ``[]`` when all are changes. Give it whenever you can. Without it, see ``waterfall_totals``.
    """
    import matplotlib.pyplot as plt
    import numpy as np

    chart_style()
    n = len(labels)
    total_idx = (
        {(i + n if i < 0 else i) for i in totals if -n <= i < n}
        if totals is not None
        else waterfall_totals(labels, [float(v) for v in values])
    )
    pos = np.arange(n)

    bottoms: list[float] = []
    heights: list[float] = []
    colors: list[str] = []
    running = 0.0
    for i, raw in enumerate(values):
        v = float(raw)
        if i in total_idx:
            bottoms.append(0.0)
            heights.append(v)
            colors.append("#1B365D")
            running = v
        else:
            bottoms.append(running if v >= 0 else running + v)
            heights.append(abs(v))
            colors.append("#0F766E" if v >= 0 else "#BE123C")
            running += v

    fig, ax = plt.subplots(figsize=figsize)
    bars = ax.bar(pos, heights, bottom=bottoms, width=0.56, color=colors)
    for i, (bar, raw) in enumerate(zip(bars, values, strict=False)):
        v = float(raw)
        is_neg_total = i in total_idx and v < 0
        y_pos = bar.get_y() + bar.get_height()
        prefix = "+" if (i not in total_idx and v > 0) else ""
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            y_pos,
            f"{prefix}{_fmt_num(v, fmt, pct_fraction=pct_fraction)}",
            ha="center",
            va="top" if is_neg_total else "bottom",
            fontsize=8.8,
            fontweight="bold" if i in total_idx else "normal",
            color="#0F172A",
        )
    ax.axhline(0, color="#94A3B8", linewidth=0.8)
    ax.set_xticks(pos)
    ax.set_xticklabels(labels, rotation=18 if n > 6 else 0, ha="right" if n > 6 else "center")
    if ylabel:
        ax.set_ylabel(ylabel)
    if title:
        ax.set_title(title, loc="left", color="#0F172A", pad=18 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color="#64748B")
    return save_fig(fig, path, source=source)
