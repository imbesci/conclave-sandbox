"""Board-Ready Deliverable Generators (.docx, .xlsx with live Excel formulas, .pptx IC memos, .pdf IC memos).

Office deliverables (.docx, .xlsx, .pptx) are powered by Extend-HQ's Rust-backed processors in `.office`:
- `.xlsx` via `duke_sheets` (live formula evaluation, styling, strict H5 formula-injection neutralization).
- `.docx` via `extend_pages`-verified OOXML generation (styles, tables, headers/footers, comments, provenance).
- `.pptx` via `extend_slides`-verified OOXML generation (slideMaster/slideLayout/theme, native DrawingML tables,
  speaker notes, watermarks).
- `.pdf` as multi-page PDF 1.4 with per-page footers: Helvetica (cp1252) for text it can write, and the letters used of
  DejaVu Sans, embedded, for the rest (Polish, Greek, Cyrillic, ...).
"""

from __future__ import annotations

from typing import Any

from sandbox_mcp.office.docx.creating import create_docx
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.xlsx.creating import create_xlsx


def build_financial_model_xlsx(
    *,
    title: str,
    subtitle: str = "",
    tables: list[dict[str, Any]] | None = None,
    assumptions: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
) -> bytes:
    """Generate a styled, evaluated, byte-deterministic OOXML .xlsx financial model via Extend-HQ DukeSheets."""
    data, _ = create_xlsx(
        title=title,
        subtitle=subtitle,
        tables=tables,
        assumptions=assumptions,
        provenance=provenance,
        template="financial_model_xlsx",
    )
    return data


def build_ic_memo_docx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
) -> bytes:
    """Generate a styled, byte-deterministic OOXML .docx IC Memo verified via Extend-HQ extend-pages."""
    data, _ = create_docx(
        title=title,
        subtitle=subtitle,
        sections=sections,
        tables=tables,
        provenance=provenance,
        template="ic_memo_docx",
    )
    return data


def build_ic_memo_pptx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
    theme: str | dict[str, Any] | None = None,
    brand: dict[str, Any] | None = None,
    template_bytes: bytes | None = None,
    logo_bytes: bytes | None = None,
    logo_dark_bytes: bytes | None = None,
) -> bytes:
    """Generate a standards-compliant, byte-deterministic OOXML .pptx IC Memo deck verified via Extend-HQ extend-slides."""
    data, _ = create_pptx(
        title=title,
        subtitle=subtitle,
        sections=sections,
        tables=tables,
        provenance=provenance,
        template="ic_memo_pptx",
        theme=theme,
        brand=brand,
        template_bytes=template_bytes,
        logo_bytes=logo_bytes,
        logo_dark_bytes=logo_dark_bytes,
    )
    return data
