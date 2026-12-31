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
from sandbox_mcp.office.audit.part_audit import XmlPartAudit
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri


def _check_element_attributes(part: XmlPartAudit, el, loc, uri) -> None:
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
        _check_odf_values(part, odf_vals, has_formula_type)
    in_odf_spreadsheet = any(a_loc == "spreadsheet" for a_loc, _, _ in part.ancestors)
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
                    part.report({"kind": "odf_anim_formula", "part": part.name, "reason": areason})
                continue
            if (not in_odf_spreadsheet) and (av.strip().lower().startswith("ooow:") or loc == "sequence"):
                wreason = _audit_ooow_formula(av, seq_name=el_odf_name)
                if wreason is not None:
                    part.report({"kind": "odf_writer_formula", "part": part.name, "reason": wreason})
                continue
            ods_expr = _normalize_ods_formula(av)
            reason = explain_unsafe_excel_formula(
                ods_expr, allowed_names_lower=part.safe_names_lower, require_leading_equals=True
            )
            _defer_or_report_ods_formula(part, ods_expr, reason)
        elif aloc == "expression" and loc == "named-expression":
            _check_ods_named_expression(part, av, el_odf_name)
        else:
            _check_ods_condition(part, loc, av, aloc)
