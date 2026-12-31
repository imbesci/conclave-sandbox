from __future__ import annotations

from sandbox_mcp.office.audit.odf_conditions import (
    _check_ods_condition,
    _check_ods_named_expression,
    _defer_or_report_ods_formula,
)
from sandbox_mcp.office.audit.odf_elements import _check_odf_values
from sandbox_mcp.office.audit.ods_formulas import (
    _audit_ooow_formula,
    _audit_smil_anim_formula,
    _normalize_ods_formula,
)
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri


def _check_element_attributes(
    pname: str,
    defined_entries: list[tuple[str, str, str]],
    declared_names: set[str],
    safe_names: set[str],
    deferred_formulas: list[tuple[str, str | None, str, str]],
    seen_deferred: set[tuple[str, str]] | None,
    declared_names_lower: set[str] | None,
    safe_names_lower: set[str] | None,
    ancestors: list[tuple[str, str, str | None]],
    el,
    loc,
    uri,
    _record_violation,
) -> None:
    odf_types: list[str] = []
    odf_vals: list[str] = []
    el_odf_name = ""
    for ak, av in el.attrib.items():
        if not av:
            continue
        aloc = _local_name(ak)
        a_uri = _ns_uri(ak).lower()
        if aloc == "type":
            odf_types.append(av.strip().lower())
        elif aloc == "value":
            odf_vals.append(av.strip())
        elif aloc == "name" and (not el_odf_name or "opendocument" in a_uri or "calcext" in a_uri):
            el_odf_name = av.strip()
    is_cf_entry_loc = loc in (
        "color-scale-entry",
        "formatting-entry",
        "data-bar",
        "icon-set-entry",
    )
    has_formula_type = any(t == "formula" for t in odf_types)
    if odf_vals and (has_formula_type or is_cf_entry_loc):
        _check_odf_values(
            pname,
            deferred_formulas,
            seen_deferred,
            safe_names_lower,
            _record_violation,
            odf_vals,
            has_formula_type,
        )
    in_odf_spreadsheet = any(a_loc == "spreadsheet" for a_loc, _, _ in ancestors)
    for ak, av in el.attrib.items():
        if not av:
            continue
        aloc = _local_name(ak)
        a_uri = _ns_uri(ak).lower()
        if aloc == "formula":
            if "drawing" in a_uri or (not a_uri and "drawing" in uri.lower()):
                continue
            if "animation" in a_uri or (not a_uri and "animation" in uri.lower()):
                areason = _audit_smil_anim_formula(av)
                if areason is not None:
                    _record_violation({"kind": "odf_anim_formula", "part": pname, "reason": areason})
                continue
            if (not in_odf_spreadsheet) and (av.strip().lower().startswith("ooow:") or loc == "sequence"):
                wreason = _audit_ooow_formula(av, seq_name=el_odf_name)
                if wreason is not None:
                    _record_violation({"kind": "odf_writer_formula", "part": pname, "reason": wreason})
                continue
            ods_expr = _normalize_ods_formula(av)
            reason = explain_unsafe_excel_formula(
                ods_expr, allowed_names_lower=safe_names_lower, require_leading_equals=True
            )
            _defer_or_report_ods_formula(
                pname, deferred_formulas, seen_deferred, _record_violation, ods_expr, reason
            )
        elif aloc == "expression" and loc == "named-expression":
            _check_ods_named_expression(
                pname,
                defined_entries,
                declared_names,
                safe_names,
                declared_names_lower,
                safe_names_lower,
                av,
                _record_violation,
                el_odf_name,
            )
        else:
            _check_ods_condition(
                pname,
                deferred_formulas,
                seen_deferred,
                safe_names_lower,
                loc,
                av,
                _record_violation,
                aloc,
            )
