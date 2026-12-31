from __future__ import annotations

import io
import threading
import zipfile
from typing import Any

from sandbox_mcp.office.audit.dangerous_parts import _audit_plain_zip_entries, _find_dangerous_parts
from sandbox_mcp.office.audit.package_links import PackageLinks
from sandbox_mcp.office.audit.package_parts import audit_package_parts
from sandbox_mcp.office.audit.package_scan import PackageScan, ScanLimits
from sandbox_mcp.office.audit.part_audit import FormulaFindings
from sandbox_mcp.office.audit.xml_parts import _finalize_xml_formula_audit
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds


def audit_ooxml_zip_stream(
    raw: bytes,
    *,
    expect_ooxml: bool,
    max_input_bytes: int = 100_000_000,
    max_entries: int = 10_000,
    max_entry_bytes: int = 60_000_000,
    max_total_bytes: int = 120_000_000,
    max_ratio: int = 500,
    on_nested: Any | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Memory-bounded, streaming OOXML + general-ZIP export auditor (H-1, M-1, M-6, Lows).

    Never materializes large XML worksheets into Python `bytes` or full DOMs:
    - Streams `[Content_Types].xml`, `*.rels`, Excel formulas, and Word fields via `lxml.iterparse` in O(1) RAM.
    - Detects binary `.xlsb` workbooks from parsed `[Content_Types].xml` AND `.rels` targets (catches `b&#105;nary`,
      UTF-16, and renamed `xl/wb.bin`), and ONLY allows binary spreadsheet parts to skip XML parsing when the
      `duke_sheets` binary audit actually ran and succeeded (M-1).
    - Allows ordinary non-OOXML ZIPs with case-differing names (`README.md` + `readme.md`), while rejecting
      case-insensitive duplicates in OOXML packages.
    - Allows clean native PowerPoint AND Word chart `.xlsx` embeddings (including `%20`-encoded targets) and
      recursively audits EVERY nested archive/Office file anywhere in the ZIP (including `xl/media/` and ZIPs
      containing decoy paths like `ppt/notes.txt`).
    """
    try:
        validate_office_input_bounds(
            raw,
            max_input_bytes=max_input_bytes,
            max_entries=max_entries,
            max_entry_bytes=max_entry_bytes,
            max_total_bytes=max_total_bytes,
            max_ratio=max_ratio,
        )
    except Exception as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"

    limits = ScanLimits(max_entry_bytes, max_total_bytes, deadline, cancel_event)
    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            scan = PackageScan(zf, limits, on_nested, zf.infolist())
            return _audit_archive(scan, expect_ooxml=expect_ooxml)
    except TimeoutError as exc:
        return f"workbook export blocked: {exc}"
    except ValueError as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError, OSError) as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"


def _audit_archive(scan: PackageScan, *, expect_ooxml: bool) -> str | None:
    error = scan.index_entries()
    if error is not None:
        return error
    if not scan.looks_ooxml and not scan.looks_odf:
        return _audit_plain_zip_entries(
            expect_ooxml,
            scan.limits.max_entry_bytes,
            scan.limits.max_total_bytes,
            scan.on_nested,
            scan.limits.deadline,
            scan.limits.cancel_event,
            scan.zf,
            scan.infos,
        )
    if scan.has_ci_dupe is not None:
        return f"workbook export blocked: unreadable or unsafe archive (duplicate entry: {scan.has_ci_dupe})"
    if scan.looks_odf:
        for low, info in scan.info_by_low.items():
            if low.startswith(("basic/", "scripts/", "dialogs/")):
                return f"Office export blocked: disallowed active content ({info.filename})"
    return _audit_package(scan)


def _audit_package(scan: PackageScan) -> str | None:
    findings = FormulaFindings(stop_on_violation=True)
    links = PackageLinks()
    error = links.read_content_types(scan, findings)
    if error is None:
        error = links.read_relationships(scan, findings)
    if error is None:
        error = _find_dangerous_parts(scan.info_by_low, links.rels_records, links.allowed_chart_xlsx)
    if error is not None:
        return error
    if links.has_binary_workbook:
        return (
            "workbook export blocked: binary Excel (.xlsb) exports are not supported; "
            "save and export as .xlsx instead"
        )
    error = links.match_targets(scan)
    if error is None:
        error = audit_package_parts(scan, links, findings)
    if error is not None:
        return error
    _finalize_xml_formula_audit(
        findings, deadline=scan.limits.deadline, cancel_event=scan.limits.cancel_event
    )
    return _first_violation(findings)


def _first_violation(findings: FormulaFindings) -> str | None:
    if not findings.violations:
        return None
    first = findings.violations[0]
    if first.get("kind") == "word_field":
        return f"Office export blocked: disallowed active content or external relationships ({first.get('part')}:fields)"
    loc = first.get("part") or first.get("sheet") or "workbook"
    if first.get("cell"):
        loc = f"{loc}!{first['cell']}"
    elif first.get("name"):
        loc = f"{loc} definedName={first['name']}"
    detail = first.get("reason") or first.get("kind") or "disallowed formula"
    return f"workbook export blocked: disallowed Excel formula at {loc} ({detail})"
