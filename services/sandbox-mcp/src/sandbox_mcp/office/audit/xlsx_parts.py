from __future__ import annotations

import io
from typing import Any

from sandbox_mcp.office.audit.content_types import _xml_declared_parts
from sandbox_mcp.office.audit.streams import _looks_like_xml_bytes
from sandbox_mcp.office.audit.xml_parts import _finalize_xml_formula_audit, _stream_audit_xml_part


def _audit_xlsx_xml_formulas(
    parts: dict[str, bytes],
    *,
    allow_binary_spreadsheet_parts: bool = False,
) -> list[dict[str, Any]]:
    """Streaming, extension-agnostic, folder-agnostic, comment-safe & namespace-agnostic XML formula audit across
    EVERY XML-like part in the archive (`*.XML`, `*.dat`, extensionless parts, `docProps/*`, `*.rels`)."""
    violations: list[dict[str, Any]] = []
    declared_xml = _xml_declared_parts(parts, allow_binary_spreadsheet_parts=allow_binary_spreadsheet_parts)
    defined_entries: list[tuple[str, str, str]] = []
    declared_names: set[str] = set()
    safe_names: set[str] = set()
    deferred_formulas: list[tuple[str, str | None, str, str]] = []
    pivot_field_names_lower: set[str] = set()
    pivot_item_names_lower: set[str] = set()

    ordered_items = sorted(
        parts.items(),
        key=lambda kv: (
            0 if "workbook" in kv[0].lower() else (1 if "worksheet" not in kv[0].lower() else 2),
            kv[0],
        ),
    )
    for pname, raw in ordered_items:
        plow = pname.lower()
        if plow == "[content_types].xml":
            continue
        must_be_xml = plow.endswith((".xml", ".rels")) or plow in declared_xml
        if not must_be_xml and not _looks_like_xml_bytes(raw):
            continue
        try:
            _stream_audit_xml_part(
                pname,
                io.BytesIO(raw),
                defined_entries=defined_entries,
                declared_names=declared_names,
                safe_names=safe_names,
                deferred_formulas=deferred_formulas,
                violations=violations,
                check_word_fields=False,
                pivot_field_names_lower=pivot_field_names_lower,
                pivot_item_names_lower=pivot_item_names_lower,
            )
        except Exception:
            if must_be_xml:
                violations.append({"kind": "malformed_xml", "part": pname, "reason": "malformed XML"})
    _finalize_xml_formula_audit(
        defined_entries,
        declared_names,
        safe_names,
        deferred_formulas,
        violations,
        pivot_field_names_lower=pivot_field_names_lower,
        pivot_item_names_lower=pivot_item_names_lower,
    )
    return violations
