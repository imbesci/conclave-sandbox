from __future__ import annotations

import io
from typing import Any

from sandbox_mcp.office.audit.content_types import _xml_declared_parts
from sandbox_mcp.office.audit.part_audit import FormulaFindings
from sandbox_mcp.office.audit.streams import _looks_like_xml_bytes
from sandbox_mcp.office.audit.xml_parts import _finalize_xml_formula_audit, _stream_audit_xml_part


def _audit_xlsx_xml_formulas(
    parts: dict[str, bytes],
    *,
    allow_binary_spreadsheet_parts: bool = False,
) -> list[dict[str, Any]]:
    """Streaming, extension-agnostic, folder-agnostic, comment-safe & namespace-agnostic XML formula audit across
    EVERY XML-like part in the archive (`*.XML`, `*.dat`, extensionless parts, `docProps/*`, `*.rels`)."""
    findings = FormulaFindings()
    declared_xml = _xml_declared_parts(parts, allow_binary_spreadsheet_parts=allow_binary_spreadsheet_parts)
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
            findings.forget_what_was_seen()
            _stream_audit_xml_part(pname, io.BytesIO(raw), findings)
        except Exception:
            if must_be_xml:
                findings.violations.append(
                    {"kind": "malformed_xml", "part": pname, "reason": "malformed XML"}
                )
    _finalize_xml_formula_audit(findings)
    return findings.violations
