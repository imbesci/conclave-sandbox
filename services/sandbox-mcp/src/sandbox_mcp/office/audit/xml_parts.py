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
from sandbox_mcp.office.audit.part_audit import FormulaFindings, XmlPartAudit
from sandbox_mcp.office.audit.pivot_names import _add_pivot_name, _NameUnion
from sandbox_mcp.office.audit.streams import _check_audit_abort, _clear_stream_element
from sandbox_mcp.office.audit.violations import _describe_tag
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
    findings: FormulaFindings,
    *,
    check_word_fields: bool = False,
    check_ods_formulas: bool = False,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    allow_odf_manifest_doctype: bool = False,
) -> _SafeXmlGuardStream:
    """Single-pass, strict O(1)-memory streaming XML auditor (`lxml.iterparse` with immediate element clearing)
    for SpreadsheetML formulas/links, OpenDocument `.ods` formulas/active content, AND WordML DDE/INCLUDE/nested fields (H-1..H-3, M-1..M-3, L-3)."""
    part = XmlPartAudit(pname, findings)
    guarded, ctx = _open_guarded_parser(stream, deadline, cancel_event, allow_odf_manifest_doctype)
    el_count = 0
    tag_cache: dict[Any, tuple[str, str, bool, bool, bool]] = {}
    for ev, el in ctx:
        if ev == "start-ns":
            _record_xml_ns(el, findings.seen_ns_prefixes, findings.seen_ns_uris)
            continue
        el_count += 1
        if (el_count & 1023) == 0:
            _check_audit_abort(deadline, cancel_event)
        raw_tag = el.tag
        cached = tag_cache.get(raw_tag)
        if cached is None:
            cached = _describe_tag(findings.seen_tags, tag_cache, raw_tag)
        loc, uri, is_ss, is_wml, is_odf = cached
        is_wml = check_word_fields and is_wml
        is_stream_text_el = (is_ss and loc in _SS_STREAM_TEXT_LOCALS) or (
            is_wml and loc in _WML_STREAM_TEXT_LOCALS
        )
        if ev == "start":
            _record_attribute_names(part, el)
            if check_ods_formulas and part.odf_script_depth > 0 and not is_odf:
                part.odf_script_has_content = True
            if check_ods_formulas and is_odf:
                _check_odf_element(part, el, loc, uri)
                _check_element_attributes(part, el, loc, uri)
            if is_ss:
                _record_pivot_names(part, el, loc)
                _check_formula_attributes(part, el, loc)
            part.ancestors.append((loc, uri, el.get("r") if loc == "c" else None))
            _enter_text_element(part, is_stream_text_el)
            if is_wml:
                _enter_word_element(part, el, loc)
            continue

        _check_formula_text(part, el, loc, is_ss)
        if is_wml:
            _collect_field_instructions(part, el, loc)
        if check_ods_formulas and is_odf and part.odf_script_depth > 0:
            _leave_odf_script_element(part, el, loc)
        if is_stream_text_el and part.in_text_el_depth > 0:
            part.in_text_el_depth -= 1
            if part.in_text_el_depth == 0:
                part.text_el_children = 0
        if part.in_text_el_depth == 0:
            _clear_stream_element(el)
    return guarded


def _record_attribute_names(part: XmlPartAudit, el) -> None:
    for ak in el.attrib:
        if ak not in part.seen_attrs:
            _check_xml_name_len(ak)
            part.seen_attrs.add(ak)
            if len(part.seen_attrs) > _MAX_DISTINCT_XML_ATTRS:
                raise ValueError("excessive distinct XML attribute names")
            if _local_name(ak) == "formula":
                part.formula_attr_keys.add(ak)


def _record_pivot_names(part: XmlPartAudit, el, loc: str) -> None:
    fields, items = part.findings.pivot_field_names_lower, part.findings.pivot_item_names_lower
    parent_loc = part.ancestors[-1][0] if part.ancestors else ""
    if loc in ("cacheField", "pivotField", "calculatedMember"):
        _add_pivot_name(fields, el.get("name") or "", cap=_MAX_DEFINED_NAMES)
    elif loc in ("s", "n", "d") and parent_loc in ("sharedItems", "groupItems"):
        _add_pivot_name(items, el.get("v") or "", cap=_MAX_PIVOT_ITEM_NAMES, numeric=loc == "n")
    elif loc == "item" and parent_loc == "items":
        _add_pivot_name(items, el.get("n") or "", cap=_MAX_PIVOT_ITEM_NAMES)


def _enter_text_element(part: XmlPartAudit, is_stream_text_el: bool) -> None:
    """Count the elements nested in the text of a formula or a field instruction, and refuse too many."""
    if part.in_text_el_depth > 0:
        part.text_el_children += 1
        if part.text_el_children > _MAX_TEXT_EL_CHILDREN:
            part.report(
                {
                    "kind": "oversized_formula_xml",
                    "part": part.name,
                    "reason": "excessive nested elements inside formula/instruction tag",
                }
            )
    if is_stream_text_el:
        if part.in_text_el_depth == 0:
            part.text_el_children = 0
        part.in_text_el_depth += 1


def _enter_word_element(part: XmlPartAudit, el, loc: str) -> None:
    if loc == "p":
        part.word_p_stacks.append([])
    elif loc in ("ins", "moveTo"):
        part.word_ins_depth += 1
    elif loc in ("del", "moveFrom"):
        part.word_del_depth += 1
    else:
        _check_simple_field(part, el, loc)


def _leave_odf_script_element(part: XmlPartAudit, el, loc: str) -> None:
    if (el.text and el.text.strip()) or (loc != "script" and el.tail and el.tail.strip()):
        part.odf_script_has_content = True
    if loc == "script":
        part.odf_script_depth -= 1
        if part.odf_script_depth == 0 and part.odf_script_has_content:
            part.report(
                {
                    "kind": "odf_script",
                    "part": part.name,
                    "reason": "disallowed ODF active element: script",
                }
            )


def _finalize_xml_formula_audit(
    findings: FormulaFindings,
    *,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> None:
    """Validate all `<definedName>` entries against the full declared-name set, then recheck deferred formulas."""
    declared_lower = {n.lower() for n in findings.declared_names}
    final_safe: set[str] = set()
    final_safe_lower: set[str] = set()
    for idx, (pname, name, expr) in enumerate(findings.defined_entries):
        if (idx & 255) == 0:
            _check_audit_abort(deadline, cancel_event)
        reason = explain_unsafe_excel_formula(
            expr, allowed_names_lower=declared_lower, require_leading_equals=False, allow_multi_area=True
        )
        if reason is not None:
            findings.violations.append(
                {"kind": "xml_defined_name", "name": name, "part": pname, "reason": reason}
            )
        elif name:
            final_safe.add(name)
            final_safe_lower.add(name.lower())
    findings.safe_names.clear()
    findings.safe_names.update(final_safe)
    piv_allowed = _NameUnion(
        final_safe_lower, findings.pivot_field_names_lower, findings.pivot_item_names_lower
    )
    for idx, (vkind, cell_ref, pname, expr) in enumerate(findings.deferred_formulas):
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
            findings.violations.append(v)
