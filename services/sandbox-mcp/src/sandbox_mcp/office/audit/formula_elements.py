from __future__ import annotations

from typing import Any

from sandbox_mcp.office.audit.limits import _MAX_DEFERRED_FORMULAS, _MAX_DEFINED_NAMES, _MAX_FORMULA_TEXT_LEN
from sandbox_mcp.office.audit.streams import _DISALLOWED_EXCEL_AUTO_PREFIXES
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.relationships import _local_name
from sandbox_mcp.office.xml_names import _PLAIN_NUMBER_RE


def _check_formula_attributes(
    pname: str,
    deferred_formulas: list[tuple[str, str | None, str, str]],
    seen_deferred: set[tuple[str, str]] | None,
    safe_names_lower: set[str] | None,
    pivot_allowed,
    formula_attr_keys: set[Any],
    el,
    loc,
    _record_violation,
) -> None:
    if loc == "cfvo":
        for ak, av in el.attrib.items():
            if not av or _local_name(ak) != "val":
                continue
            cfvo_expr = av.strip()
            if not cfvo_expr or _PLAIN_NUMBER_RE.fullmatch(cfvo_expr):
                continue
            if len(cfvo_expr) > _MAX_FORMULA_TEXT_LEN:
                _record_violation(
                    {
                        "kind": "conditional_formatting_formula",
                        "part": pname,
                        "reason": "oversized formula",
                    }
                )
            else:
                reason = explain_unsafe_excel_formula(
                    cfvo_expr, allowed_names_lower=safe_names_lower, require_leading_equals=False
                )
                if reason is not None:
                    if reason.startswith(("unknown identifier", "unexpected col reference")):
                        dkey = ("conditional_formatting_formula", cfvo_expr)
                        if dkey not in seen_deferred:
                            if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                _record_violation(
                                    {
                                        "kind": "conditional_formatting_formula",
                                        "part": pname,
                                        "reason": "too many unresolved formula references",
                                    }
                                )
                            seen_deferred.add(dkey)
                            deferred_formulas.append(
                                ("conditional_formatting_formula", None, pname, cfvo_expr)
                            )
                    else:
                        _record_violation(
                            {
                                "kind": "conditional_formatting_formula",
                                "part": pname,
                                "reason": reason,
                            }
                        )
    if formula_attr_keys:
        for fk in formula_attr_keys:
            av = el.attrib.get(fk)
            if av and av.strip():
                attr_expr = av.strip()
                if len(attr_expr) > _MAX_FORMULA_TEXT_LEN:
                    _record_violation(
                        {
                            "kind": f"xml_{loc}_formula",
                            "part": pname,
                            "reason": "oversized formula",
                        }
                    )
                else:
                    is_piv_loc = loc in ("cacheField", "calculatedItem", "calculatedMember")
                    reason = explain_unsafe_excel_formula(
                        attr_expr,
                        allowed_names_lower=pivot_allowed if is_piv_loc else safe_names_lower,
                        require_leading_equals=False,
                        allow_pivot_quoted_names=is_piv_loc,
                    )
                    if reason is not None:
                        if reason.startswith(("unknown identifier", "unexpected col reference")):
                            vkind_p = f"pivot_{loc}_formula" if is_piv_loc else f"xml_{loc}_formula"
                            dkey = (vkind_p, attr_expr)
                            if dkey not in seen_deferred:
                                if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                    _record_violation(
                                        {
                                            "kind": vkind_p,
                                            "part": pname,
                                            "reason": "too many unresolved formula references",
                                        }
                                    )
                                seen_deferred.add(dkey)
                                deferred_formulas.append((vkind_p, None, pname, attr_expr))
                        else:
                            _record_violation({"kind": f"xml_{loc}_formula", "part": pname, "reason": reason})


def _check_formula_text(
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
    is_ss,
    _record_violation,
) -> None:
    if ancestors:
        ancestors.pop()
    parent_loc, _parent_uri, parent_r = ancestors[-1] if ancestors else ("", "", None)

    if is_ss:
        if loc == "definedName":
            name = str(el.get("name") or "")
            if name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
                _record_violation(
                    {
                        "kind": "auto_macro_defined_name",
                        "name": name,
                        "part": pname,
                        "reason": "disallowed auto-macro name",
                    }
                )
            else:
                if len(defined_entries) >= _MAX_DEFINED_NAMES:
                    _record_violation(
                        {
                            "kind": "xml_defined_name",
                            "name": name,
                            "part": pname,
                            "reason": "excessive defined names",
                        }
                    )
                if name:
                    declared_names.add(name)
                    declared_names_lower.add(name.lower())
                expr = "".join(el.itertext()).strip()
                if len(expr) > _MAX_FORMULA_TEXT_LEN:
                    _record_violation(
                        {
                            "kind": "xml_defined_name",
                            "name": name,
                            "part": pname,
                            "reason": "oversized formula",
                        }
                    )
                elif expr:
                    defined_entries.append((pname, name, expr))
                    if (
                        explain_unsafe_excel_formula(
                            expr,
                            allowed_names_lower=declared_names_lower,
                            require_leading_equals=False,
                            allow_multi_area=True,
                        )
                        is None
                        and name
                    ):
                        safe_names.add(name)
                        safe_names_lower.add(name.lower())
        elif loc in ("ddeLink", "oleLink"):
            _record_violation({"kind": f"xml_{loc}", "part": pname, "reason": f"disallowed {loc}"})
        elif (
            loc in ("f", "calculatedColumnFormula", "totalsRowFormula")
            or (loc == "formula" and parent_loc == "cfRule")
            or (loc in ("formula1", "formula2") and parent_loc == "dataValidation")
        ):
            expr = "".join(el.itertext()).strip()
            if len(expr) > _MAX_FORMULA_TEXT_LEN:
                _record_violation({"kind": f"xml_{loc}", "part": pname, "reason": "oversized formula"})
            elif expr:
                if loc == "formula":
                    vkind = "conditional_formatting_formula"
                elif loc in ("formula1", "formula2"):
                    vkind = "data_validation_formula"
                else:
                    vkind = f"xml_{loc}"
                cell_ref = (
                    parent_r
                    if (loc in ("f", "calculatedColumnFormula", "totalsRowFormula") and parent_loc == "c")
                    else None
                )
                reason = explain_unsafe_excel_formula(
                    expr, allowed_names_lower=safe_names_lower, require_leading_equals=False
                )
                if reason is not None:
                    if reason.startswith(("unknown identifier", "unexpected col reference")):
                        dkey = (vkind, expr)
                        if dkey not in seen_deferred:
                            if len(deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
                                _record_violation(
                                    {
                                        "kind": vkind,
                                        "part": pname,
                                        "reason": "too many unresolved formula references",
                                    }
                                )
                            seen_deferred.add(dkey)
                            deferred_formulas.append((vkind, cell_ref, pname, expr))
                    else:
                        v: dict[str, Any] = {"kind": vkind, "part": pname, "reason": reason}
                        if cell_ref:
                            v["cell"] = cell_ref
                        _record_violation(v)
