from __future__ import annotations

from sandbox_mcp.office.audit.limits import _MAX_DEFERRED_FORMULAS, _MAX_DEFINED_NAMES
from sandbox_mcp.office.audit.ods_conditions import _audit_ods_condition
from sandbox_mcp.office.audit.ods_formulas import _normalize_ods_formula
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.word_fields import _is_safe_external_hyperlink


def _defer_or_report_ods_formula(
    pname: str,
    deferred_formulas: list[tuple[str, str | None, str, str]],
    seen_deferred: set[tuple[str, str]] | None,
    _record_violation,
    ods_expr,
    reason,
) -> None:
    if reason is not None:
        if reason.startswith(("unknown identifier", "unexpected col reference")):
            dkey = ("ods_formula", ods_expr)
            if dkey not in seen_deferred:
                if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                    _record_violation(
                        {
                            "kind": "ods_formula",
                            "part": pname,
                            "reason": "too many unresolved formula references",
                        }
                    )
                seen_deferred.add(dkey)
                deferred_formulas.append(("ods_formula", None, pname, ods_expr.removeprefix("=")))
        else:
            _record_violation({"kind": "ods_formula", "part": pname, "reason": reason})


def _check_ods_named_expression(
    pname: str,
    defined_entries: list[tuple[str, str, str]],
    declared_names: set[str],
    safe_names: set[str],
    declared_names_lower: set[str] | None,
    safe_names_lower: set[str] | None,
    av,
    _record_violation,
    el_odf_name,
) -> None:
    if len(defined_entries) >= _MAX_DEFINED_NAMES or len(declared_names) >= _MAX_DEFINED_NAMES:
        _record_violation(
            {
                "kind": "ods_named_expression",
                "part": pname,
                "reason": "excessive ODF named expressions",
            }
        )
    ods_expr = _normalize_ods_formula(av)
    nname = el_odf_name
    if nname:
        declared_names.add(nname)
        declared_names_lower.add(nname.lower())
    defined_entries.append((pname, nname, ods_expr.removeprefix("=")))
    reason = explain_unsafe_excel_formula(
        ods_expr,
        allowed_names_lower=declared_names_lower,
        require_leading_equals=True,
        allow_multi_area=True,
    )
    if reason is not None and not reason.startswith(("unknown identifier", "unexpected col reference")):
        _record_violation(
            {
                "kind": "ods_named_expression",
                "name": nname,
                "part": pname,
                "reason": reason,
            }
        )
    elif reason is None and nname:
        safe_names.add(nname)
        safe_names_lower.add(nname.lower())


def _check_ods_condition(
    pname: str,
    deferred_formulas: list[tuple[str, str | None, str, str]],
    seen_deferred: set[tuple[str, str]] | None,
    safe_names_lower: set[str] | None,
    loc,
    av,
    _record_violation,
    aloc,
) -> None:
    if (aloc == "condition" and loc in ("content-validation", "map")) or (
        aloc == "value" and loc == "condition"
    ):
        cond_deferred: list[str] = []
        creason = _audit_ods_condition(av, safe_names_lower=safe_names_lower, deferred_out=cond_deferred)
        if creason is not None:
            _record_violation({"kind": "ods_condition", "part": pname, "reason": creason})
        else:
            for norm_body in cond_deferred:
                dkey = ("ods_condition", norm_body)
                if dkey not in seen_deferred:
                    if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                        _record_violation(
                            {
                                "kind": "ods_condition",
                                "part": pname,
                                "reason": "too many unresolved formula references",
                            }
                        )
                        break
                    seen_deferred.add(dkey)
                    deferred_formulas.append(("ods_condition", None, pname, norm_body.removeprefix("=")))
    elif aloc in ("href", "image-data"):
        av_low = av.strip().lower()
        if loc == "a" and aloc == "href":
            if not _is_safe_external_hyperlink(av):
                _record_violation(
                    {
                        "kind": "ods_hyperlink",
                        "part": pname,
                        "reason": "disallowed ODF hyperlink",
                    }
                )
        elif (
            "://" in av_low
            or av_low.startswith(
                (
                    "file:",
                    "vnd.sun.star",
                    "javascript:",
                    "data:",
                    "//",
                    "\\\\",
                    "smb:",
                    "ftp:",
                    "http:",
                    "https:",
                    "../",
                )
            )
            or "/../" in av_low
        ):
            _record_violation(
                {
                    "kind": "ods_external_href",
                    "part": pname,
                    "reason": "disallowed external ODF href",
                }
            )
