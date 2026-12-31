from __future__ import annotations

from sandbox_mcp.office.audit.limits import _MAX_FORMULA_TEXT_LEN, _ODF_SAFE_COND_FUNCS, _ODS_FUNC_PFX_RE
from sandbox_mcp.office.audit.ods_formulas import (
    _extract_balanced_call_bodies,
    _iter_call_names,
    _mask_odf_double_quoted,
    _normalize_ods_formula,
)
from sandbox_mcp.office.formulas.function_names import _SAFE_EXCEL_FUNCTION_NAMES
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula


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
            if deferred_out is not None and res.startswith(
                ("unknown identifier", "unexpected col reference")
            ):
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
