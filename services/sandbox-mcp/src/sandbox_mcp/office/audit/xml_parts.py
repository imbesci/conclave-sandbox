from __future__ import annotations

import threading
from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.audit.element_attributes import _check_element_attributes
from sandbox_mcp.office.audit.field_elements import _check_simple_field, _collect_field_instructions
from sandbox_mcp.office.audit.formula_elements import _check_formula_attributes, _check_formula_text
from sandbox_mcp.office.audit.limits import (
    _MAX_DEFINED_NAMES,
    _MAX_PIVOT_ITEM_NAMES,
    _MAX_TEXT_EL_CHILDREN,
    _SS_STREAM_TEXT_LOCALS,
    _WML_STREAM_TEXT_LOCALS,
)
from sandbox_mcp.office.audit.odf_elements import _check_odf_element
from sandbox_mcp.office.audit.pivot_names import _add_pivot_name, _NameUnion
from sandbox_mcp.office.audit.streams import _check_audit_abort, _clear_stream_element
from sandbox_mcp.office.audit.violations import _describe_tag, _FirstViolationError
from sandbox_mcp.office.audit.xml_guard import _SafeXmlGuardStream
from sandbox_mcp.office.audit.xml_guard_limits import (
    _MAX_DISTINCT_XML_ATTRS,
    _check_xml_name_len,
    _record_xml_ns,
)
from sandbox_mcp.office.formulas.safety import explain_unsafe_excel_formula
from sandbox_mcp.office.sanitizing.relationships import _local_name


def _open_guarded_parser(
    stream: Any,
    deadline: float | None,
    cancel_event: threading.Event | None,
    allow_odf_manifest_doctype: bool,
):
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
    return guarded, ctx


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

    guarded, ctx = _open_guarded_parser(stream, deadline, cancel_event, allow_odf_manifest_doctype)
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
            cached = _describe_tag(seen_tags, tag_cache, raw_tag)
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
                odf_script_depth, odf_script_has_content = _check_odf_element(
                    pname,
                    defined_entries,
                    declared_names,
                    declared_names_lower,
                    odf_script_depth,
                    odf_script_has_content,
                    el,
                    loc,
                    uri,
                    _record_violation,
                )
                _check_element_attributes(
                    pname,
                    defined_entries,
                    declared_names,
                    safe_names,
                    deferred_formulas,
                    seen_deferred,
                    declared_names_lower,
                    safe_names_lower,
                    ancestors,
                    el,
                    loc,
                    uri,
                    _record_violation,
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
                _check_formula_attributes(
                    pname,
                    deferred_formulas,
                    seen_deferred,
                    safe_names_lower,
                    pivot_allowed,
                    formula_attr_keys,
                    el,
                    loc,
                    _record_violation,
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
                else:
                    _check_simple_field(
                        pname, word_ins_depth, word_del_depth, word_p_stacks, el, loc, _record_violation
                    )
            continue

        _check_formula_text(
            pname,
            defined_entries,
            declared_names,
            safe_names,
            deferred_formulas,
            seen_deferred,
            declared_names_lower,
            safe_names_lower,
            ancestors,
            el,
            loc,
            is_ss,
            _record_violation,
        )

        if check_word_fields and is_wml:
            word_ins_depth, word_del_depth = _collect_field_instructions(
                pname, word_ins_depth, word_del_depth, word_p_stacks, el, loc, _record_violation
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
