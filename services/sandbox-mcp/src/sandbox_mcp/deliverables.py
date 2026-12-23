"""Board-Ready Deliverable Generators (.docx, .xlsx with live Excel formulas, .pptx IC memos, .pdf IC memos).

Office deliverables (.docx, .xlsx, .pptx) are powered by Extend-HQ's Rust-backed processors in `.office`:
- `.xlsx` via `duke_sheets` (live formula evaluation, styling, strict H5 formula-injection neutralization).
- `.docx` via `extend_pages`-verified OOXML generation (styles, tables, headers/footers, comments, provenance).
- `.pptx` via `extend_slides`-verified OOXML generation (slideMaster/slideLayout/theme, native DrawingML tables,
  speaker notes, watermarks).
- `.pdf` via zero-dependency multi-page PDF 1.4 with `/Encoding /WinAnsiEncoding` (cp1252) and per-page footers.
"""

from __future__ import annotations

import hashlib
import io
from typing import Any

from .office import (
    DeliverableProvenance,
    create_docx,
    create_pptx,
    create_xlsx,
)
from .office import escape_spreadsheet_text as _escape_spreadsheet_text
from .office import is_safe_excel_formula as _is_safe_excel_formula

__all__ = [
    "DeliverableProvenance",
    "_escape_spreadsheet_text",
    "_is_safe_excel_formula",
    "build_financial_model_xlsx",
    "build_ic_memo_docx",
    "build_ic_memo_pdf",
    "build_ic_memo_pptx",
]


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
) -> bytes:
    """Generate a standards-compliant, byte-deterministic OOXML .pptx IC Memo deck verified via Extend-HQ extend-slides."""
    data, _ = create_pptx(
        title=title,
        subtitle=subtitle,
        sections=sections,
        tables=tables,
        provenance=provenance,
        template="ic_memo_pptx",
    )
    return data


# ---------------------------------------------------------------- .pdf IC Memo (Multi-Page + WinAnsiEncoding)


_PDF_ASCII_MAP = str.maketrans(
    {
        "≥": ">=",
        "≤": "<=",
        "Δ": "Delta",
        "−": "-",
        "–": "-",
        "—": "-",
        "→": "->",
        "←": "<-",
        "×": "x",
        "≈": "~",
        "≠": "!=",
    }
)


def _pdf_escape(s: str) -> str:
    """Transliterate math/finance symbols, encode as WinAnsi (cp1252), and escape PDF string delimiters (M9, Pass2-M26)."""
    raw = s.translate(_PDF_ASCII_MAP).encode("cp1252", errors="replace")
    parts: list[str] = []
    for b in raw:
        if b in (0x5C, 0x28, 0x29):
            parts.append("\\" + chr(b))
        elif 0x20 <= b <= 0x7E:
            parts.append(chr(b))
        else:
            parts.append(f"\\{b:03o}")
    return "".join(parts)


def _wrap_text(text: str, width: int = 86) -> list[str]:
    words = text.split()
    lines: list[str] = []
    cur = ""
    for w in words:
        if cur and len(cur) + 1 + len(w) > width:
            lines.append(cur)
            cur = w
        else:
            cur = f"{cur} {w}" if cur else w
    if cur:
        lines.append(cur)
    return lines or [""]


def build_ic_memo_pdf(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
) -> bytes:
    """Generate a multi-page PDF 1.4 Investment Committee Memo with WinAnsiEncoding, automatic page breaks,
    per-page Conclave provenance watermarks, and `/Info` metadata (M9, H4)."""
    pages_cmds: list[list[str]] = []

    def _start_page(first: bool) -> tuple[list[str], int]:
        cmds: list[str] = []
        if first:
            cmds.append("0.118 0.247 0.620 rg 0 712 612 80 re f")
            cmds.append(f"1 1 1 rg BT /F2 18 Tf 40 755 Td ({_pdf_escape(title[:80])}) Tj ET")
            cmds.append(
                f"0.82 0.88 0.98 rg BT /F1 10 Tf 40 732 Td ({_pdf_escape((subtitle or 'Investment Committee Memo · Conclave Verified')[:100])}) Tj ET"
            )
            cmds.append(f"0.42 0.45 0.50 rg BT /F1 8 Tf 40 694 Td ({_pdf_escape(provenance.watermark[:120])}) Tj ET")
            return cmds, 668
        cmds.append("0.118 0.247 0.620 rg 0 756 612 36 re f")
        cmds.append(f"1 1 1 rg BT /F2 11 Tf 40 770 Td ({_pdf_escape(title[:80])} (continued)) Tj ET")
        return cmds, 732

    def _finish_page(cmds: list[str], page_num: int, total_pages: int) -> bytes:
        footer = [
            "0.93 0.95 0.98 rg 36 28 540 36 re f",
            f"0.118 0.247 0.620 rg BT /F2 8 Tf 44 50 Td ({_pdf_escape(provenance.watermark[:105])}) Tj ET",
            (
                f"0.35 0.38 0.42 rg BT /F1 8 Tf 44 37 Td "
                f"({_pdf_escape(f'Page {page_num}/{total_pages} · Generated {provenance.generated_at} · Conclave Compliance Envelope')}) Tj ET"
            ),
        ]
        return "\n".join(cmds + footer).encode("ascii")

    cur_cmds, y = _start_page(first=True)

    def ensure_space(needed: int) -> None:
        nonlocal cur_cmds, y
        if y - needed < 82:
            pages_cmds.append(cur_cmds)
            cur_cmds, y = _start_page(first=False)

    for sec in sections or [{"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}]:
        ensure_space(32)
        heading = str(sec.get("heading") or "Section")
        cur_cmds.append(f"0.118 0.247 0.620 rg BT /F2 12 Tf 40 {y} Td ({_pdf_escape(heading[:90])}) Tj ET")
        y -= 16
        if sec.get("text"):
            for ln in _wrap_text(str(sec["text"]), 88):
                ensure_space(15)
                cur_cmds.append(f"0.15 0.16 0.18 rg BT /F1 10 Tf 44 {y} Td ({_pdf_escape(ln)}) Tj ET")
                y -= 13
        for b in sec.get("bullets") or []:
            for idx, ln in enumerate(_wrap_text(str(b), 84)):
                ensure_space(15)
                prefix = "- " if idx == 0 else "  "
                cur_cmds.append(f"0.15 0.16 0.18 rg BT /F1 10 Tf 48 {y} Td ({_pdf_escape(prefix + ln)}) Tj ET")
                y -= 13
        y -= 10

    for tbl in tables or []:
        ensure_space(42)
        tname = str(tbl.get("name") or "Financial Summary")
        cur_cmds.append(f"0.118 0.247 0.620 rg BT /F2 12 Tf 40 {y} Td ({_pdf_escape(tname[:90])}) Tj ET")
        y -= 16
        cols = [str(c) for c in (tbl.get("columns") or [])]
        if cols:
            for ln in _wrap_text(" | ".join(cols), 92):
                ensure_space(14)
                cur_cmds.append(f"0.118 0.247 0.620 rg BT /F2 9 Tf 44 {y} Td ({_pdf_escape(ln)}) Tj ET")
                y -= 13
        for row in tbl.get("rows") or []:
            row_str = " | ".join(str(x) for x in row)
            for idx, ln in enumerate(_wrap_text(row_str, 92)):
                ensure_space(13)
                prefix = "  " if idx > 0 else ""
                cur_cmds.append(
                    f"0.15 0.16 0.18 rg BT /F1 9 Tf 44 {y} Td ({_pdf_escape(prefix + ln)}) Tj ET"
                )
                y -= 12
        y -= 10

    pages_cmds.append(cur_cmds)
    total_pages = len(pages_cmds)
    page_streams = [_finish_page(c, idx, total_pages) for idx, c in enumerate(pages_cmds, start=1)]
    digest = hashlib.sha256(b"".join(page_streams)).hexdigest()[:16]

    page_obj_ids = [5 + 2 * i for i in range(total_pages)]
    kids_ref = " ".join(f"{pid} 0 R" for pid in page_obj_ids)
    objs: list[bytes] = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        f"<< /Type /Pages /Kids [{kids_ref}] /Count {total_pages} >>".encode("ascii"),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>",
    ]
    for i, stream in enumerate(page_streams):
        content_id = 6 + 2 * i
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {content_id} 0 R >>".encode("ascii")
        )
        objs.append(b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream")

    info_id = len(objs) + 1
    objs.append(
        (
            f"<< /Title ({_pdf_escape(title)}) "
            f"/Author (Conclave Verified Sandbox) "
            f"/Subject ({_pdf_escape(provenance.watermark)}) "
            f"/Keywords ({_pdf_escape(', '.join(provenance.sources) + ' | sha256:' + digest)}) "
            f"/Producer (Conclave Sandbox Deliverables) >>"
        ).encode("ascii")
    )

    out = io.BytesIO()
    out.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets: list[int] = [0]
    for i, obj in enumerate(objs, start=1):
        offsets.append(out.tell())
        out.write(f"{i} 0 obj\n".encode("ascii"))
        out.write(obj)
        out.write(b"\nendobj\n")
    xref_pos = out.tell()
    out.write(f"xref\n0 {len(objs) + 1}\n".encode("ascii"))
    out.write(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.write(f"{off:010d} 00000 n \n".encode("ascii"))
    out.write(
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R /Info {info_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return out.getvalue()
