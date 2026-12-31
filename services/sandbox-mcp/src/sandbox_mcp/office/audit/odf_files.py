from __future__ import annotations

import io
import threading
from typing import Any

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
    violations: list[dict[str, Any]] = []
    defined_entries: list[tuple[str, str, str]] = []
    declared_names: set[str] = set()
    safe_names: set[str] = set()
    deferred_formulas: list[tuple[str, str | None, str, str]] = []
    try:
        try:
            _stream_audit_xml_part(
                name,
                io.BytesIO(data),
                defined_entries=defined_entries,
                declared_names=declared_names,
                safe_names=safe_names,
                deferred_formulas=deferred_formulas,
                violations=violations,
                check_word_fields=False,
                stop_on_violation=True,
                deadline=deadline,
                cancel_event=cancel_event,
                check_ods_formulas=True,
            )
        except _FirstViolationError:
            pass
        _finalize_xml_formula_audit(
            defined_entries,
            declared_names,
            safe_names,
            deferred_formulas,
            violations,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if violations:
            first = violations[0]
            detail = first.get("reason") or first.get("kind") or "disallowed formula"
            return f"workbook export blocked: disallowed ODF formula/active content in {name} ({detail})"
        return None
    except TimeoutError as exc:
        return f"workbook export blocked: {exc}"
    except Exception as exc:
        return f"workbook export blocked: unreadable or unsafe flat ODF XML ({exc})"
