from __future__ import annotations

from sandbox_mcp.office.audit.limits import _MAX_DEFERRED_FORMULAS, _MAX_DEFINED_NAMES
from sandbox_mcp.office.audit.ods_conditions import _audit_ods_condition
from sandbox_mcp.office.audit.ods_formulas import _normalize_ods_formula
from sandbox_mcp.office.audit.part_audit import XmlPartAudit
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.word_fields import _is_safe_external_hyperlink


def _defer_or_report_ods_formula(part: XmlPartAudit, ods_expr, reason) -> None:
    if reason is not None:
        if reason.startswith(("unknown identifier", "unexpected col reference")):
            part.defer("ods_formula", None, ods_expr, ods_expr.removeprefix("="))
        else:
            part.report({"kind": "ods_formula", "part": part.name, "reason": reason})


def _check_ods_named_expression(part: XmlPartAudit, av, el_odf_name) -> None:
    if len(part.defined_entries) >= _MAX_DEFINED_NAMES or len(part.declared_names) >= _MAX_DEFINED_NAMES:
        part.report(
            {
                "kind": "ods_named_expression",
                "part": part.name,
                "reason": "excessive ODF named expressions",
            }
        )
    ods_expr = _normalize_ods_formula(av)
    nname = el_odf_name
    if nname:
        part.declared_names.add(nname)
        part.declared_names_lower.add(nname.lower())
    part.defined_entries.append((part.name, nname, ods_expr.removeprefix("=")))
    reason = explain_unsafe_excel_formula(
        ods_expr,
        allowed_names_lower=part.declared_names_lower,
        require_leading_equals=True,
        allow_multi_area=True,
    )
    if reason is not None and not reason.startswith(("unknown identifier", "unexpected col reference")):
        part.report(
            {
                "kind": "ods_named_expression",
                "name": nname,
                "part": part.name,
                "reason": reason,
            }
        )
    elif reason is None and nname:
        part.safe_names.add(nname)
        part.safe_names_lower.add(nname.lower())


def _check_ods_condition(part: XmlPartAudit, loc, av, aloc) -> None:
    if (aloc == "condition" and loc in ("content-validation", "map")) or (
        aloc == "value" and loc == "condition"
    ):
        cond_deferred: list[str] = []
        creason = _audit_ods_condition(av, safe_names_lower=part.safe_names_lower, deferred_out=cond_deferred)
        if creason is not None:
            part.report({"kind": "ods_condition", "part": part.name, "reason": creason})
        else:
            for norm_body in cond_deferred:
                dkey = ("ods_condition", norm_body)
                if dkey not in part.seen_deferred:
                    if len(part.deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                        part.report(
                            {
                                "kind": "ods_condition",
                                "part": part.name,
                                "reason": "too many unresolved formula references",
                            }
                        )
                        break
                    part.seen_deferred.add(dkey)
                    part.deferred_formulas.append(
                        ("ods_condition", None, part.name, norm_body.removeprefix("="))
                    )
    elif aloc in ("href", "image-data"):
        av_low = av.strip().lower()
        if loc == "a" and aloc == "href":
            if not _is_safe_external_hyperlink(av):
                part.report(
                    {
                        "kind": "ods_hyperlink",
                        "part": part.name,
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
            part.report(
                {
                    "kind": "ods_external_href",
                    "part": part.name,
                    "reason": "disallowed external ODF href",
                }
            )
