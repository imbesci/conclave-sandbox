from __future__ import annotations

from typing import Any

from sandbox_mcp.office.audit.limits import _MAX_DEFINED_NAMES, _MAX_FORMULA_TEXT_LEN
from sandbox_mcp.office.audit.part_audit import XmlPartAudit
from sandbox_mcp.office.audit.streams import _DISALLOWED_EXCEL_AUTO_PREFIXES
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.relationships import _local_name
from sandbox_mcp.office.xml_names import _PLAIN_NUMBER_RE


def _check_formula_attributes(part: XmlPartAudit, el, loc) -> None:
    if loc == "cfvo":
        for ak, av in el.attrib.items():
            if not av or _local_name(ak) != "val":
                continue
            cfvo_expr = av.strip()
            if not cfvo_expr or _PLAIN_NUMBER_RE.fullmatch(cfvo_expr):
                continue
            if len(cfvo_expr) > _MAX_FORMULA_TEXT_LEN:
                part.report(
                    {
                        "kind": "conditional_formatting_formula",
                        "part": part.name,
                        "reason": "oversized formula",
                    }
                )
            else:
                reason = explain_unsafe_excel_formula(
                    cfvo_expr, allowed_names_lower=part.safe_names_lower, require_leading_equals=False
                )
                if reason is not None:
                    if reason.startswith(("unknown identifier", "unexpected col reference")):
                        part.defer("conditional_formatting_formula", None, cfvo_expr, cfvo_expr)
                    else:
                        part.report(
                            {
                                "kind": "conditional_formatting_formula",
                                "part": part.name,
                                "reason": reason,
                            }
                        )
    if part.formula_attr_keys:
        for fk in part.formula_attr_keys:
            av = el.attrib.get(fk)
            if av and av.strip():
                attr_expr = av.strip()
                if len(attr_expr) > _MAX_FORMULA_TEXT_LEN:
                    part.report(
                        {
                            "kind": f"xml_{loc}_formula",
                            "part": part.name,
                            "reason": "oversized formula",
                        }
                    )
                else:
                    is_piv_loc = loc in ("cacheField", "calculatedItem", "calculatedMember")
                    reason = explain_unsafe_excel_formula(
                        attr_expr,
                        allowed_names_lower=part.pivot_allowed if is_piv_loc else part.safe_names_lower,
                        require_leading_equals=False,
                        allow_pivot_quoted_names=is_piv_loc,
                    )
                    if reason is not None:
                        if reason.startswith(("unknown identifier", "unexpected col reference")):
                            vkind_p = f"pivot_{loc}_formula" if is_piv_loc else f"xml_{loc}_formula"
                            part.defer(vkind_p, None, attr_expr, attr_expr)
                        else:
                            part.report({"kind": f"xml_{loc}_formula", "part": part.name, "reason": reason})


def _check_formula_text(part: XmlPartAudit, el, loc, is_ss) -> None:
    if part.ancestors:
        part.ancestors.pop()
    parent_loc, _parent_uri, parent_r = part.ancestors[-1] if part.ancestors else ("", "", None)

    if is_ss:
        if loc == "definedName":
            name = str(el.get("name") or "")
            if name.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
                part.report(
                    {
                        "kind": "auto_macro_defined_name",
                        "name": name,
                        "part": part.name,
                        "reason": "disallowed auto-macro name",
                    }
                )
            else:
                if len(part.defined_entries) >= _MAX_DEFINED_NAMES:
                    part.report(
                        {
                            "kind": "xml_defined_name",
                            "name": name,
                            "part": part.name,
                            "reason": "excessive defined names",
                        }
                    )
                if name:
                    part.declared_names.add(name)
                    part.declared_names_lower.add(name.lower())
                expr = "".join(el.itertext()).strip()
                if len(expr) > _MAX_FORMULA_TEXT_LEN:
                    part.report(
                        {
                            "kind": "xml_defined_name",
                            "name": name,
                            "part": part.name,
                            "reason": "oversized formula",
                        }
                    )
                elif expr:
                    part.defined_entries.append((part.name, name, expr))
                    if (
                        explain_unsafe_excel_formula(
                            expr,
                            allowed_names_lower=part.declared_names_lower,
                            require_leading_equals=False,
                            allow_multi_area=True,
                        )
                        is None
                        and name
                    ):
                        part.safe_names.add(name)
                        part.safe_names_lower.add(name.lower())
        elif loc in ("ddeLink", "oleLink"):
            part.report({"kind": f"xml_{loc}", "part": part.name, "reason": f"disallowed {loc}"})
        elif (
            loc in ("f", "calculatedColumnFormula", "totalsRowFormula")
            or (loc == "formula" and parent_loc == "cfRule")
            or (loc in ("formula1", "formula2") and parent_loc == "dataValidation")
        ):
            expr = "".join(el.itertext()).strip()
            if len(expr) > _MAX_FORMULA_TEXT_LEN:
                part.report({"kind": f"xml_{loc}", "part": part.name, "reason": "oversized formula"})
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
                    expr, allowed_names_lower=part.safe_names_lower, require_leading_equals=False
                )
                if reason is not None:
                    if reason.startswith(("unknown identifier", "unexpected col reference")):
                        part.defer(vkind, cell_ref, expr, expr)
                    else:
                        v: dict[str, Any] = {"kind": vkind, "part": part.name, "reason": reason}
                        if cell_ref:
                            v["cell"] = cell_ref
                        part.report(v)
