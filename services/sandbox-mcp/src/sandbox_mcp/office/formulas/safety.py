from __future__ import annotations

from collections.abc import Container

from sandbox_mcp.office.formulas.grammar import FormulaGrammar
from sandbox_mcp.office.formulas.tokens import _tokenize_excel_formula

_MAX_FORMULA_CHARS = 8_192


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
    if not expr or len(expr) > _MAX_FORMULA_CHARS:
        return "empty or oversized formula"
    if require_leading_equals and not expr.startswith("="):
        return "missing leading '='"
    body = expr.removeprefix("=").strip()
    if not body:
        return "empty formula body"
    tokens = _tokenize_excel_formula(body, allow_pivot_quoted_names=allow_pivot_quoted_names)
    if not tokens:
        return "disallowed syntax, external reference, or unclosed quote"
    if allowed_names_lower is None:
        allowed_names_lower = {name.lower() for name in allowed_names or ()}
    return FormulaGrammar(tokens, allowed_names_lower, allow_multi_area).first_problem()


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
