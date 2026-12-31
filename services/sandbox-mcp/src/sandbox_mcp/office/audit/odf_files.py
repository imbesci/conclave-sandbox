from __future__ import annotations

import io
import threading

from sandbox_mcp.office.audit.part_audit import FormulaFindings
from sandbox_mcp.office.audit.violations import _FirstViolationError
from sandbox_mcp.office.audit.xml_parts import _finalize_xml_formula_audit, _stream_audit_xml_part


def audit_odf_flat_xml(
    data: bytes,
    *,
    name: str = "document.fods",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """L-2: Stream-audit flat OpenDocument XML files (`.fods`, `.fodt`, `.fodp`) for disallowed formulas & active content."""
    findings = FormulaFindings(stop_on_violation=True)
    try:
        try:
            _stream_audit_xml_part(
                name,
                io.BytesIO(data),
                findings,
                check_ods_formulas=True,
                deadline=deadline,
                cancel_event=cancel_event,
            )
        except _FirstViolationError:
            pass
        _finalize_xml_formula_audit(findings, deadline=deadline, cancel_event=cancel_event)
        if findings.violations:
            first = findings.violations[0]
            detail = first.get("reason") or first.get("kind") or "disallowed formula"
            return f"workbook export blocked: disallowed ODF formula/active content in {name} ({detail})"
        return None
    except TimeoutError as exc:
        return f"workbook export blocked: {exc}"
    except Exception as exc:
        return f"workbook export blocked: unreadable or unsafe flat ODF XML ({exc})"
