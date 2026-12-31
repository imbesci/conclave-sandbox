from __future__ import annotations

import re
from collections.abc import Iterator

from sandbox_mcp.office.audit.limits import (
    _MAX_FORMULA_TEXT_LEN,
    _ODS_BRACKET_RE,
    _ODS_ENDPOINT_RE,
    _ODS_ERR_BRACKET_RE,
    _ODS_FUNC_PFX_RE,
    _ODS_SIMPLE_SHEET_RE,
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


_ODF_LITERAL_RE = re.compile(
    r"""
    "(?:[^"]|"")*+"
    | '(?:[^']|'')*+'
    | \[(?:[^'\]]|'(?:[^']|'')*+')*+\]
    """,
    re.VERBOSE,
)


_ODF_LITERAL_OPEN_RE = re.compile(r"""["'\[]""")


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
        "sum",
        "round",
        "phd",
        "sqrt",
        "pow",
        "or",
        "xor",
        "and",
        "not",
        "eq",
        "neq",
        "leq",
        "geq",
        "l",
        "g",
        "mean",
        "min",
        "max",
        "sin",
        "cos",
        "tan",
        "asin",
        "acos",
        "atan",
        "abs",
        "sign",
        "count",
        "product",
        "if",
        "pi",
        "e",
        "true",
        "false",
        "page",
        "char",
        "word",
        "para",
        "graf",
        "tables",
        "ole",
        "figure",
        "illustration",
        "table",
        "text",
        "drawing",
    }
)


_OOOW_CELL_REF_RE = re.compile(
    r"<(?:[A-Za-z0-9_.-]+\.)?[A-Za-z]{1,3}\d+(?::(?:[A-Za-z0-9_.-]+\.)?[A-Za-z]{1,3}\d+)?>"
)


_SMIL_ANIM_FUNCS = frozenset(
    {
        "abs",
        "sqrt",
        "sin",
        "cos",
        "tan",
        "asin",
        "acos",
        "atan",
        "exp",
        "log",
        "min",
        "max",
        "if",
        "rand",
        "pi",
        "e",
    }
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
