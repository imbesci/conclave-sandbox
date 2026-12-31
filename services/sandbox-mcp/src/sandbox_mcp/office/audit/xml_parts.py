from __future__ import annotations

import threading
from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.audit.limits import (
    _INTEGRAL_DECIMAL_RE,
    _MAX_DEFERRED_FORMULAS,
    _MAX_DEFINED_NAMES,
    _MAX_FORMULA_TEXT_LEN,
    _MAX_PIVOT_ITEM_NAMES,
    _MAX_PIVOT_NAME_LEN,
    _MAX_TEXT_EL_CHILDREN,
    _MAX_WORD_FIELD_CHUNKS,
    _MAX_WORD_FIELD_NESTING,
    _ODF_DANGEROUS_ELEMENTS,
    _SS_STREAM_TEXT_LOCALS,
    _WML_STREAM_TEXT_LOCALS,
)
from sandbox_mcp.office.audit.ods_conditions import _audit_ods_condition
from sandbox_mcp.office.audit.ods_formulas import (
    _SAFE_ODF_PRESENTATION_ACTIONS,
    _audit_ooow_formula,
    _audit_smil_anim_formula,
    _normalize_ods_formula,
)
from sandbox_mcp.office.audit.streams import (
    _DISALLOWED_EXCEL_AUTO_PREFIXES,
    _check_audit_abort,
    _clear_stream_element,
    _is_spreadsheet_ns,
)
from sandbox_mcp.office.audit.xml_guard import (
    _MAX_DISTINCT_XML_ATTRS,
    _MAX_DISTINCT_XML_TAGS,
    _check_xml_name_len,
    _record_xml_ns,
    _SafeXmlGuardStream,
)
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri
from sandbox_mcp.office.sanitizing.word_fields import _is_dangerous_word_field, _is_safe_external_hyperlink
from sandbox_mcp.office.xml_names import _PLAIN_NUMBER_RE


class _NameUnion:
    """M-1: Live, read-only union of name sets, so testing one pivot formula never copies 50,000 item names."""

    __slots__ = ("_sets",)

    def __init__(self, *sets: set[str]) -> None:
        self._sets = sets

    def __contains__(self, name: object) -> bool:
        return any(name in s for s in self._sets)


def _add_pivot_name(names: set[str], raw_name: str, *, cap: int, numeric: bool = False) -> None:
    """M-1: Record a PivotTable field/item caption as Excel can write it in a formula: exactly as stored (`'Revenue '`),
    trimmed, and for numeric items without a redundant `.0` (`2024.0` -> `2024`)."""
    stripped = raw_name.strip()
    if not stripped or len(raw_name) > _MAX_PIVOT_NAME_LEN:
        return
    if stripped.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
        return
    variants = [raw_name.lower(), stripped.lower()]
    if numeric and _INTEGRAL_DECIMAL_RE.fullmatch(stripped):
        variants.append(stripped.split(".", 1)[0])
    for variant in variants:
        if len(names) < cap:
            names.add(variant)


class _FirstViolationError(Exception):
    """Internal fast-abort sentinel so streaming audits stop at the first definite violation in O(1) RAM (H-2)."""


def _stream_audit_xml_part(
    pname: str,
    stream: Any,
    *,
    defined_entries: list[tuple[str, str, str]],
    declared_names: set[str],
    safe_names: set[str],
    deferred_formulas: list[tuple[str, str | None, str, str]],
    violations: list[dict[str, Any]],
    check_word_fields: bool = False,
    stop_on_violation: bool = False,
    seen_deferred: set[tuple[str, str]] | None = None,
    declared_names_lower: set[str] | None = None,
    safe_names_lower: set[str] | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    check_ods_formulas: bool = False,
    seen_tags: set[Any] | None = None,
    seen_attrs: set[Any] | None = None,
    seen_ns_prefixes: set[str] | None = None,
    seen_ns_uris: set[str] | None = None,
    pivot_field_names_lower: set[str] | None = None,
    pivot_item_names_lower: set[str] | None = None,
    allow_odf_manifest_doctype: bool = False,
) -> _SafeXmlGuardStream:
    """Single-pass, strict O(1)-memory streaming XML auditor (`lxml.iterparse` with immediate element clearing)
    for SpreadsheetML formulas/links, OpenDocument `.ods` formulas/active content, AND WordML DDE/INCLUDE/nested fields (H-1..H-3, M-1..M-3, L-3)."""
    ancestors: list[tuple[str, str, str | None]] = []
    in_text_el_depth = 0
    text_el_children = 0
    odf_script_depth = 0
    odf_script_has_content = False
    word_ins_depth = 0
    word_del_depth = 0
    word_p_stacks: list[list[list[Any]]] = []
    if seen_deferred is None:
        seen_deferred = set()
    if declared_names_lower is None:
        declared_names_lower = {n.lower() for n in declared_names}
    if safe_names_lower is None:
        safe_names_lower = {n.lower() for n in safe_names}
    if seen_tags is None:
        seen_tags = set()
    if seen_attrs is None:
        seen_attrs = set()
    if seen_ns_prefixes is None:
        seen_ns_prefixes = set()
    if seen_ns_uris is None:
        seen_ns_uris = set()
    if pivot_field_names_lower is None:
        pivot_field_names_lower = set()
    if pivot_item_names_lower is None:
        pivot_item_names_lower = set()
    pivot_allowed = _NameUnion(safe_names_lower, pivot_field_names_lower, pivot_item_names_lower)
    formula_attr_keys: set[Any] = {ak for ak in seen_attrs if _local_name(ak) == "formula"}

    def _record_violation(v: dict[str, Any]) -> None:
        violations.append(v)
        if stop_on_violation:
            raise _FirstViolationError

    guarded = (
        stream
        if isinstance(stream, _SafeXmlGuardStream)
        else _SafeXmlGuardStream(
            stream,
            deadline=deadline,
            cancel_event=cancel_event,
            allow_odf_manifest_doctype=allow_odf_manifest_doctype,
        )
    )
    ctx = LET.iterparse(
        guarded,
        events=("start-ns", "start", "end"),
        resolve_entities=False,
        no_network=True,
        dtd_validation=False,
        load_dtd=False,
        huge_tree=False,
        recover=False,
        remove_comments=True,
        remove_pis=True,
    )
    el_count = 0
    tag_cache: dict[Any, tuple[str, str, bool, bool, bool]] = {}
    for ev, el in ctx:
        if ev == "start-ns":
            _record_xml_ns(el, seen_ns_prefixes, seen_ns_uris)
            continue
        el_count += 1
        if (el_count & 1023) == 0:
            _check_audit_abort(deadline, cancel_event)
        raw_tag = el.tag
        cached = tag_cache.get(raw_tag)
        if cached is None:
            if raw_tag not in seen_tags:
                _check_xml_name_len(raw_tag)
                seen_tags.add(raw_tag)
                if len(seen_tags) > _MAX_DISTINCT_XML_TAGS:
                    raise ValueError("excessive distinct XML tag names")
            loc = _local_name(raw_tag)
            uri = _ns_uri(raw_tag)
            ulow = uri.lower()
            is_odf_ns = (
                "opendocument" in ulow
                or "calc/ext" in ulow
                or "calcext" in ulow
                or "openoffice" in ulow
                or "libreoffice" in ulow
            )
            cached = (loc, uri, _is_spreadsheet_ns(uri), "wordprocessingml" in ulow, is_odf_ns)
            if len(tag_cache) < 256:
                tag_cache[raw_tag] = cached
        loc, uri, is_ss, is_wml, is_odf = cached
        if ev == "start":
            for ak in el.attrib:
                if ak not in seen_attrs:
                    _check_xml_name_len(ak)
                    seen_attrs.add(ak)
                    if len(seen_attrs) > _MAX_DISTINCT_XML_ATTRS:
                        raise ValueError("excessive distinct XML attribute names")
                    if _local_name(ak) == "formula":
                        formula_attr_keys.add(ak)
            if check_ods_formulas and odf_script_depth > 0 and not is_odf:
                odf_script_has_content = True
            if check_ods_formulas and is_odf:
                if loc == "script":
                    odf_script_depth += 1
                    if odf_script_depth == 1:
                        odf_script_has_content = any(
                            _local_name(ak) in ("href", "src") and av.strip() for ak, av in el.attrib.items()
                        )
                    else:
                        odf_script_has_content = True
                elif odf_script_depth > 0 and (
                    loc not in ("libraries", "library-embedded")
                    or any(_local_name(ak) in ("href", "src") and av.strip() for ak, av in el.attrib.items())
                ):
                    odf_script_has_content = True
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
                        acts_safe = bool(act_vals) and all(
                            a in _SAFE_ODF_PRESENTATION_ACTIONS for a in act_vals
                        )
                        hrefs_safe = not href_vals or (
                            all(a in ("show", "none") for a in act_vals)
                            and all(
                                hv.startswith("#")
                                and len(hv) > 1
                                and not any(ord(c) < 32 for c in hv)
                                and not any(
                                    bad in hv.lower()
                                    for bad in ("://", "file:", "javascript:", "vnd.sun.star", "\\")
                                )
                                for hv in href_vals
                            )
                        )
                        if not has_dangerous_attr and acts_safe and hrefs_safe:
                            allow_pres_nav = True
                    if not allow_pres_nav:
                        _record_violation(
                            {
                                "kind": f"odf_{loc}",
                                "part": pname,
                                "reason": f"disallowed ODF active element: {loc}",
                            }
                        )
                if loc == "named-range":
                    if (
                        len(defined_entries) >= _MAX_DEFINED_NAMES
                        or len(declared_names) >= _MAX_DEFINED_NAMES
                    ):
                        _record_violation(
                            {"kind": "ods_named_range", "part": pname, "reason": "excessive ODF named ranges"}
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
                            _record_violation(
                                {
                                    "kind": "ods_named_range",
                                    "name": nname,
                                    "part": pname,
                                    "reason": "disallowed external ODF named range",
                                }
                            )
                        elif nname:
                            norm_r = _normalize_ods_formula(
                                f"=[{nrange}]" if not nrange.startswith("[") else f"={nrange}"
                            )
                            declared_names.add(nname)
                            declared_names_lower.add(nname.lower())
                            defined_entries.append((pname, nname, norm_r.removeprefix("=")))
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
                    elif aloc == "name" and (
                        not el_odf_name or "opendocument" in a_uri or "calcext" in a_uri
                    ):
                        el_odf_name = av.strip()
                is_cf_entry_loc = loc in (
                    "color-scale-entry",
                    "formatting-entry",
                    "data-bar",
                    "icon-set-entry",
                )
                has_formula_type = any(t == "formula" for t in odf_types)
                if odf_vals and (has_formula_type or is_cf_entry_loc):
                    for el_odf_val in odf_vals:
                        if not has_formula_type and (
                            _PLAIN_NUMBER_RE.fullmatch(el_odf_val)
                            or el_odf_val.lower()
                            in ("min", "max", "auto-min", "auto-max", "none", "axis", "middle")
                        ):
                            continue
                        ods_expr = _normalize_ods_formula(el_odf_val)
                        reason = explain_unsafe_excel_formula(
                            ods_expr, allowed_names_lower=safe_names_lower, require_leading_equals=True
                        )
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
                                    deferred_formulas.append(
                                        ("ods_formula", None, pname, ods_expr.removeprefix("="))
                                    )
                            else:
                                _record_violation({"kind": "ods_formula", "part": pname, "reason": reason})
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
                                _record_violation(
                                    {"kind": "odf_anim_formula", "part": pname, "reason": areason}
                                )
                            continue
                        if (not in_odf_spreadsheet) and (
                            av.strip().lower().startswith("ooow:") or loc == "sequence"
                        ):
                            wreason = _audit_ooow_formula(av, seq_name=el_odf_name)
                            if wreason is not None:
                                _record_violation(
                                    {"kind": "odf_writer_formula", "part": pname, "reason": wreason}
                                )
                            continue
                        ods_expr = _normalize_ods_formula(av)
                        reason = explain_unsafe_excel_formula(
                            ods_expr, allowed_names_lower=safe_names_lower, require_leading_equals=True
                        )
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
                                    deferred_formulas.append(
                                        ("ods_formula", None, pname, ods_expr.removeprefix("="))
                                    )
                            else:
                                _record_violation({"kind": "ods_formula", "part": pname, "reason": reason})
                    elif aloc == "expression" and loc == "named-expression":
                        if (
                            len(defined_entries) >= _MAX_DEFINED_NAMES
                            or len(declared_names) >= _MAX_DEFINED_NAMES
                        ):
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
                        if reason is not None and not reason.startswith(
                            ("unknown identifier", "unexpected col reference")
                        ):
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
                    elif (aloc == "condition" and loc in ("content-validation", "map")) or (
                        aloc == "value" and loc == "condition"
                    ):
                        cond_deferred: list[str] = []
                        creason = _audit_ods_condition(
                            av, safe_names_lower=safe_names_lower, deferred_out=cond_deferred
                        )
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
                                    deferred_formulas.append(
                                        ("ods_condition", None, pname, norm_body.removeprefix("="))
                                    )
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
            if is_ss:
                parent_loc_s = ancestors[-1][0] if ancestors else ""
                if loc in ("cacheField", "pivotField", "calculatedMember"):
                    _add_pivot_name(pivot_field_names_lower, el.get("name") or "", cap=_MAX_DEFINED_NAMES)
                elif loc in ("s", "n", "d") and parent_loc_s in ("sharedItems", "groupItems"):
                    _add_pivot_name(
                        pivot_item_names_lower,
                        el.get("v") or "",
                        cap=_MAX_PIVOT_ITEM_NAMES,
                        numeric=loc == "n",
                    )
                elif loc == "item" and parent_loc_s == "items":
                    _add_pivot_name(pivot_item_names_lower, el.get("n") or "", cap=_MAX_PIVOT_ITEM_NAMES)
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
                                        vkind_p = (
                                            f"pivot_{loc}_formula" if is_piv_loc else f"xml_{loc}_formula"
                                        )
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
                                        _record_violation(
                                            {"kind": f"xml_{loc}_formula", "part": pname, "reason": reason}
                                        )
            cell_r = el.get("r") if loc == "c" else None
            ancestors.append((loc, uri, cell_r))
            if in_text_el_depth > 0:
                text_el_children += 1
                if text_el_children > _MAX_TEXT_EL_CHILDREN:
                    _record_violation(
                        {
                            "kind": "oversized_formula_xml",
                            "part": pname,
                            "reason": "excessive nested elements inside formula/instruction tag",
                        }
                    )
            is_stream_text_el = (is_ss and loc in _SS_STREAM_TEXT_LOCALS) or (
                check_word_fields and is_wml and loc in _WML_STREAM_TEXT_LOCALS
            )
            if is_stream_text_el:
                if in_text_el_depth == 0:
                    text_el_children = 0
                in_text_el_depth += 1
            if check_word_fields and is_wml:
                if loc == "p":
                    word_p_stacks.append([])
                elif loc in ("ins", "moveTo"):
                    word_ins_depth += 1
                elif loc in ("del", "moveFrom"):
                    word_del_depth += 1
                elif loc == "fldSimple":
                    for ak, av in el.attrib.items():
                        if _local_name(ak) == "instr" and _is_dangerous_word_field(av or ""):
                            _record_violation(
                                {"kind": "word_field", "part": pname, "reason": "disallowed Word field"}
                            )
                elif loc == "fldChar" and word_p_stacks:
                    stack = word_p_stacks[-1]
                    ftype = ""
                    for ak, av in el.attrib.items():
                        if _local_name(ak) == "fldCharType":
                            a_uri_w = _ns_uri(ak).lower()
                            if not ftype or "wordprocessingml" in a_uri_w:
                                ftype = av or ""
                    if ftype == "begin":
                        if stack and not stack[-1][3]:
                            stack[-1][4] = True
                        if len(stack) >= _MAX_WORD_FIELD_NESTING:
                            _record_violation(
                                {
                                    "kind": "word_field",
                                    "part": pname,
                                    "reason": "excessive nested Word fields",
                                }
                            )
                        stack.append([[], [], [], False, False, 0, 0])
                    elif ftype == "separate" and stack:
                        if word_del_depth == 0 and word_ins_depth == 0:
                            stack[-1][3] = True
                    elif ftype == "end" and stack:
                        acc_p, rej_p, all_p, _sep, nested_in_instr, _len, _cnt = stack.pop()
                        if (
                            nested_in_instr
                            or _is_dangerous_word_field("".join(acc_p))
                            or _is_dangerous_word_field("".join(rej_p))
                            or _is_dangerous_word_field("".join(all_p))
                        ):
                            _record_violation(
                                {"kind": "word_field", "part": pname, "reason": "disallowed Word field"}
                            )
            continue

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

        if check_word_fields and is_wml:
            if loc in ("instrText", "delInstrText"):
                txt = "".join(el.itertext())
                if len(txt) > _MAX_FORMULA_TEXT_LEN:
                    _record_violation({"kind": "word_field", "part": pname, "reason": "oversized Word field"})
                if word_p_stacks and word_p_stacks[-1]:
                    top = word_p_stacks[-1][-1]
                    top[5] += len(txt)
                    top[6] += 1
                    if top[5] > _MAX_FORMULA_TEXT_LEN or top[6] > _MAX_WORD_FIELD_CHUNKS:
                        _record_violation(
                            {"kind": "word_field", "part": pname, "reason": "oversized Word field"}
                        )
                    if txt:
                        top[2].append(txt)
                        if loc != "delInstrText" and word_del_depth == 0:
                            top[0].append(txt)
                        if word_ins_depth == 0:
                            top[1].append(txt)
                elif _is_dangerous_word_field(txt):
                    _record_violation(
                        {"kind": "word_field", "part": pname, "reason": "disallowed Word field"}
                    )
            elif loc in ("ins", "moveTo") and word_ins_depth > 0:
                word_ins_depth -= 1
            elif loc in ("del", "moveFrom") and word_del_depth > 0:
                word_del_depth -= 1
            elif loc == "p" and word_p_stacks:
                stack = word_p_stacks.pop()
                for acc_p, rej_p, all_p, _sep, nested_in_instr, _len, _cnt in stack:
                    if (
                        nested_in_instr
                        or _is_dangerous_word_field("".join(acc_p))
                        or _is_dangerous_word_field("".join(rej_p))
                        or _is_dangerous_word_field("".join(all_p))
                    ):
                        _record_violation(
                            {"kind": "word_field", "part": pname, "reason": "disallowed Word field"}
                        )

        if check_ods_formulas and is_odf and odf_script_depth > 0:
            if (el.text and el.text.strip()) or (loc != "script" and el.tail and el.tail.strip()):
                odf_script_has_content = True
            if loc == "script":
                odf_script_depth -= 1
                if odf_script_depth == 0 and odf_script_has_content:
                    _record_violation(
                        {
                            "kind": "odf_script",
                            "part": pname,
                            "reason": "disallowed ODF active element: script",
                        }
                    )

        is_stream_text_el = (is_ss and loc in _SS_STREAM_TEXT_LOCALS) or (
            check_word_fields and is_wml and loc in _WML_STREAM_TEXT_LOCALS
        )
        if is_stream_text_el and in_text_el_depth > 0:
            in_text_el_depth -= 1
            if in_text_el_depth == 0:
                text_el_children = 0
        if in_text_el_depth == 0:
            _clear_stream_element(el)
    return guarded


def _finalize_xml_formula_audit(
    defined_entries: list[tuple[str, str, str]],
    declared_names: set[str],
    safe_names: set[str],
    deferred_formulas: list[tuple[str, str | None, str, str]],
    violations: list[dict[str, Any]],
    *,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    pivot_field_names_lower: set[str] | None = None,
    pivot_item_names_lower: set[str] | None = None,
) -> None:
    """Validate all `<definedName>` entries against the full declared-name set, then recheck deferred formulas."""
    declared_lower = {n.lower() for n in declared_names}
    final_safe: set[str] = set()
    final_safe_lower: set[str] = set()
    for idx, (pname, name, expr) in enumerate(defined_entries):
        if (idx & 255) == 0:
            _check_audit_abort(deadline, cancel_event)
        reason = explain_unsafe_excel_formula(
            expr, allowed_names_lower=declared_lower, require_leading_equals=False, allow_multi_area=True
        )
        if reason is not None:
            violations.append({"kind": "xml_defined_name", "name": name, "part": pname, "reason": reason})
        elif name:
            final_safe.add(name)
            final_safe_lower.add(name.lower())
    safe_names.clear()
    safe_names.update(final_safe)
    piv_allowed = _NameUnion(
        final_safe_lower, pivot_field_names_lower or set(), pivot_item_names_lower or set()
    )
    for idx, (vkind, cell_ref, pname, expr) in enumerate(deferred_formulas):
        if (idx & 255) == 0:
            _check_audit_abort(deadline, cancel_event)
        is_piv = vkind.startswith("pivot_")
        eff = piv_allowed if is_piv else final_safe_lower
        reason = explain_unsafe_excel_formula(
            expr,
            allowed_names_lower=eff,
            require_leading_equals=False,
            allow_pivot_quoted_names=is_piv,
        )
        if reason is not None:
            v: dict[str, Any] = {"kind": vkind, "part": pname, "reason": reason}
            if cell_ref:
                v["cell"] = cell_ref
            violations.append(v)
