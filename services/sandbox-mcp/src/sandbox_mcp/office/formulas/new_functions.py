from __future__ import annotations

from sandbox_mcp.office.formulas.function_names import (
    _XLFN_NO_AUTOPREFIX,
    _XLFN_SAFE_FUNCTIONS,
    _XLWS_SAFE_FUNCTIONS,
)
from sandbox_mcp.office.formulas.quoted import quote_end
from sandbox_mcp.office.formulas.tokens import _UNQUOTED_IDENT_RE


def _with_xlfn_prefix(function: str) -> str:
    name = function.upper()
    if name in _XLWS_SAFE_FUNCTIONS:
        return f"_xlfn._xlws.{name}"
    if name in _XLFN_SAFE_FUNCTIONS and name not in _XLFN_NO_AUTOPREFIX:
        return f"_xlfn.{name}"
    return function


def _normalize_xlfn_formula(expr: str) -> str:
    """Prefix Excel 2013+/365 future functions (`IFS`, `IFNA`, `XLOOKUP`, etc.) with `_xlfn.` on write
    while leaving string literals untouched so Excel evaluates them without `#NAME?` (N8)."""
    if not expr.startswith("="):
        return expr
    out = ["="]
    at = 1
    while at < len(expr):
        word = _UNQUOTED_IDENT_RE.match(expr[at:])
        if expr[at] in "\"'":
            end = quote_end(expr, at) or len(expr)
            out.append(expr[at:end])
        elif word:
            end = at + word.end()
            is_call = expr[end:].lstrip().startswith("(")
            out.append(_with_xlfn_prefix(word.group(0)) if is_call else word.group(0))
        else:
            end = at + 1
            out.append(expr[at])
        at = end
    return "".join(out)
