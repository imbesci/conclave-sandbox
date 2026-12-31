from __future__ import annotations

from collections.abc import Container
from typing import Any

from sandbox_mcp.office.formulas.function_names import (
    _SAFE_EXCEL_FUNCTION_NAMES,
    _XLFN_SAFE_FUNCTIONS,
    _XLWS_SAFE_FUNCTIONS,
)
from sandbox_mcp.office.formulas.tokens import _tokenize_excel_formula


def _open_function(tokens, frames: list[dict[str, Any]], expect_operand, idx, total, val):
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
            decided = _open_function(tokens, frames, expect_operand, idx, total, val)
            if decided is not None:
                return decided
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
            if (
                expect_operand
                or idx == 0
                or tokens[idx - 1][0] not in ("REF", "COL", "ROW", "NUMBER", "RPAREN")
            ):
                return "invalid range operator ':'"
            expect_operand = True
            idx += 1
            continue
        if kind == "COMMA":
            if not frames and not allow_multi_area:
                return "unexpected ',' outside function call"
            if frames and frames[-1]["kind"] == "FUNC":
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
