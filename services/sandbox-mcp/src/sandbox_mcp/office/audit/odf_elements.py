from __future__ import annotations

from sandbox_mcp.office.audit.limits import (
    _MAX_DEFINED_NAMES,
    _ODF_DANGEROUS_ELEMENTS,
)
from sandbox_mcp.office.audit.ods_formulas import _SAFE_ODF_PRESENTATION_ACTIONS, _normalize_ods_formula
from sandbox_mcp.office.audit.part_audit import XmlPartAudit
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri
from sandbox_mcp.office.xml_names import _PLAIN_NUMBER_RE


def _check_odf_element(part: XmlPartAudit, el, loc, uri):
    if loc == "script":
        part.odf_script_depth += 1
        if part.odf_script_depth == 1:
            part.odf_script_has_content = any(
                _local_name(ak) in ("href", "src") and av.strip() for ak, av in el.attrib.items()
            )
        else:
            part.odf_script_has_content = True
    elif part.odf_script_depth > 0 and (
        loc not in ("libraries", "library-embedded")
        or any(_local_name(ak) in ("href", "src") and av.strip() for ak, av in el.attrib.items())
    ):
        part.odf_script_has_content = True
    if loc in _ODF_DANGEROUS_ELEMENTS:
        allow_pres_nav = False
        if loc == "event-listener" and "presentation" in uri.lower():
            act_vals: list[str] = []
            href_vals: list[str] = []
            has_dangerous_attr = False
            for ak, av in el.attrib.items():
                al = _local_name(ak)
                av_s = (av or "").strip()
                if al == "action" and av_s:
                    act_vals.append(av_s.lower())
                elif al == "href" and av_s:
                    href_vals.append(av_s)
                elif al in ("macro-name", "language", "src") and av_s:
                    has_dangerous_attr = True
            acts_safe = bool(act_vals) and all(a in _SAFE_ODF_PRESENTATION_ACTIONS for a in act_vals)
            hrefs_safe = not href_vals or (
                all(a in ("show", "none") for a in act_vals)
                and all(
                    hv.startswith("#")
                    and len(hv) > 1
                    and not any(ord(c) < 32 for c in hv)
                    and not any(
                        bad in hv.lower() for bad in ("://", "file:", "javascript:", "vnd.sun.star", "\\")
                    )
                    for hv in href_vals
                )
            )
            if not has_dangerous_attr and acts_safe and hrefs_safe:
                allow_pres_nav = True
        if not allow_pres_nav:
            part.report(
                {
                    "kind": f"odf_{loc}",
                    "part": part.name,
                    "reason": f"disallowed ODF active element: {loc}",
                }
            )
    if loc == "named-range":
        if len(part.defined_entries) >= _MAX_DEFINED_NAMES or len(part.declared_names) >= _MAX_DEFINED_NAMES:
            part.report(
                {"kind": "ods_named_range", "part": part.name, "reason": "excessive ODF named ranges"}
            )
        nname = ""
        nranges: list[str] = []
        for nk, nv in el.attrib.items():
            nloc = _local_name(nk)
            n_uri = _ns_uri(nk).lower()
            if nloc == "name" and nv and (not nname or "opendocument" in n_uri):
                nname = nv.strip()
            elif nloc == "cell-range-address" and nv:
                nranges.append(nv.strip())
        for nrange in nranges:
            if "://" in nrange or "#" in nrange or "|" in nrange:
                part.report(
                    {
                        "kind": "ods_named_range",
                        "name": nname,
                        "part": part.name,
                        "reason": "disallowed external ODF named range",
                    }
                )
            elif nname:
                norm_r = _normalize_ods_formula(
                    f"=[{nrange}]" if not nrange.startswith("[") else f"={nrange}"
                )
                part.declared_names.add(nname)
                part.declared_names_lower.add(nname.lower())
                part.defined_entries.append((part.name, nname, norm_r.removeprefix("=")))


def _check_odf_values(part: XmlPartAudit, odf_vals: list[str], has_formula_type) -> None:
    for el_odf_val in odf_vals:
        if not has_formula_type and (
            _PLAIN_NUMBER_RE.fullmatch(el_odf_val)
            or el_odf_val.lower() in ("min", "max", "auto-min", "auto-max", "none", "axis", "middle")
        ):
            continue
        ods_expr = _normalize_ods_formula(el_odf_val)
        reason = explain_unsafe_excel_formula(
            ods_expr, allowed_names_lower=part.safe_names_lower, require_leading_equals=True
        )
        if reason is not None:
            if reason.startswith(("unknown identifier", "unexpected col reference")):
                part.defer("ods_formula", None, ods_expr, ods_expr.removeprefix("="))
            else:
                part.report({"kind": "ods_formula", "part": part.name, "reason": reason})
