from __future__ import annotations

import hashlib
import io
import math
from typing import Any

from sandbox_mcp.deliverables.pdf_text import _pdf_escape, _pdf_info, _PdfText
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.pptx_builder.number_format import shown_decimals


def _table_cells(rows: list[Any]) -> list[list[str]]:
    """The rows of a table as text: numbers of one column with the same decimals, and "n/a" where there is no value."""
    table = [list(r) if isinstance(r, (list, tuple)) else [r] for r in rows]

    def missing(v: Any) -> bool:
        return (
            v is None
            or (isinstance(v, float) and not math.isfinite(v))
            or (isinstance(v, str) and not v.strip())
        )

    places: dict[int, int] = {}
    for ci in range(max((len(r) for r in table), default=0)):
        floats = [r[ci] for r in table if ci < len(r) and isinstance(r[ci], float) and math.isfinite(r[ci])]
        if any(v != int(v) for v in floats):
            places[ci] = shown_decimals(floats, 1)

    def shown(v: Any, ci: int) -> str:
        if missing(v):
            return "n/a"
        if isinstance(v, float):
            if ci in places:
                return f"{v:,.{places[ci]}f}"
            return f"{v:.0f}" if 1900 <= v <= 2100 else f"{v:,.0f}"
        if isinstance(v, int) and not isinstance(v, bool) and ci in places:
            return f"{v:,}"
        return str(v)

    return [[shown(v, ci) for ci, v in enumerate(r)] for r in table]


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


def _start_page(
    title: str, subtitle: str, provenance: DeliverableProvenance, pdf, first: bool
) -> tuple[list[str], int]:
    cmds: list[str] = []
    if first:
        cmds.append("0.118 0.247 0.620 rg 0 712 612 80 re f")
        cmds.append(f"1 1 1 rg {pdf.show('F2', 18, 40, 755, title[:80])}")
        cmds.append(
            f"0.82 0.88 0.98 rg {pdf.show('F1', 10, 40, 732, (subtitle or 'Investment Committee Memo · Conclave Verified')[:100])}"
        )
        cmds.append(
            f"0.42 0.45 0.50 rg {pdf.show('F1', 8, 40, 694, provenance.watermark[:120], must_show=False)}"
        )
        return cmds, 668
    cmds.append("0.118 0.247 0.620 rg 0 756 612 36 re f")
    cmds.append(f"1 1 1 rg {pdf.show('F2', 11, 40, 770, title[:80] + ' (continued)')}")
    return cmds, 732


def _finish_page(
    provenance: DeliverableProvenance, pdf, cmds: list[str], page_num: int, total_pages: int
) -> bytes:
    footer = [
        "0.93 0.95 0.98 rg 36 28 540 36 re f",
        f"0.118 0.247 0.620 rg {pdf.show('F2', 8, 44, 50, provenance.watermark[:105], must_show=False)}",
        (
            f"0.35 0.38 0.42 rg BT /F1 8 Tf 44 37 Td "
            f"({_pdf_escape(f'Page {page_num}/{total_pages} · Generated {provenance.generated_at} · Conclave Compliance Envelope')}) Tj ET"
        ),
    ]
    return "\n".join(cmds + footer).encode("ascii")


def _assemble_pdf(title: str, provenance: DeliverableProvenance, pages_cmds: list[list[str]], pdf) -> bytes:
    total_pages = len(pages_cmds)
    page_streams = [
        _finish_page(provenance, pdf, c, idx, total_pages) for idx, c in enumerate(pages_cmds, start=1)
    ]
    digest = hashlib.sha256(b"".join(page_streams)).hexdigest()[:16]

    page_obj_ids = [5 + 2 * i for i in range(total_pages)]
    kids_ref = " ".join(f"{pid} 0 R" for pid in page_obj_ids)
    objs: list[bytes] = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        f"<< /Type /Pages /Kids [{kids_ref}] /Count {total_pages} >>".encode("ascii"),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>",
    ]
    wide_id = 5 + 2 * total_pages
    wide_objs: list[bytes] = []
    fonts = "/F1 3 0 R /F2 4 0 R"
    for name, face in sorted(pdf.wide.items()):
        fonts += f" /{name} {wide_id + len(wide_objs)} 0 R"
        wide_objs += face.objects(wide_id + len(wide_objs))
    for i, stream in enumerate(page_streams):
        content_id = 6 + 2 * i
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << {fonts} >> >> /Contents {content_id} 0 R >>".encode("ascii")
        )
        objs.append(
            b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream"
        )

    objs += wide_objs

    info_id = len(objs) + 1
    objs.append(
        (
            f"<< /Title {_pdf_info(title)} "
            f"/Author (Conclave Verified Sandbox) "
            f"/Subject {_pdf_info(provenance.watermark)} "
            f"/Keywords {_pdf_info(', '.join(provenance.sources) + ' | sha256:' + digest)} "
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
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R /Info {info_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode(
            "ascii"
        )
    )
    return out.getvalue()


def build_ic_memo_pdf(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
) -> bytes:
    """Generate a multi-page PDF 1.4 Investment Committee Memo with automatic page breaks,
    per-page Conclave provenance watermarks, and `/Info` metadata (M9, H4)."""
    pages_cmds: list[list[str]] = []
    pdf = _PdfText()

    cur_cmds, y = _start_page(title, subtitle, provenance, pdf, first=True)

    def ensure_space(needed: int) -> None:
        nonlocal cur_cmds, y
        if y - needed < 82:
            pages_cmds.append(cur_cmds)
            cur_cmds, y = _start_page(title, subtitle, provenance, pdf, first=False)

    for sec in sections or [
        {"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}
    ]:
        ensure_space(32)
        heading = str(sec.get("heading") or "Section")
        cur_cmds.append(f"0.118 0.247 0.620 rg {pdf.show('F2', 12, 40, y, heading[:90])}")
        y -= 16
        if sec.get("text"):
            for ln in _wrap_text(str(sec["text"]), 88):
                ensure_space(15)
                cur_cmds.append(f"0.15 0.16 0.18 rg {pdf.show('F1', 10, 44, y, ln)}")
                y -= 13
        for b in sec.get("bullets") or []:
            for idx, ln in enumerate(_wrap_text(str(b), 84)):
                ensure_space(15)
                prefix = "- " if idx == 0 else "  "
                cur_cmds.append(f"0.15 0.16 0.18 rg {pdf.show('F1', 10, 48, y, prefix + ln)}")
                y -= 13
        y -= 10

    for tbl in tables or []:
        ensure_space(42)
        tname = str(tbl.get("name") or "Financial Summary")
        cur_cmds.append(f"0.118 0.247 0.620 rg {pdf.show('F2', 12, 40, y, tname[:90])}")
        y -= 16
        cols = [str(c) for c in (tbl.get("columns") or [])]
        if cols:
            for ln in _wrap_text(" | ".join(cols), 92):
                ensure_space(14)
                cur_cmds.append(f"0.118 0.247 0.620 rg {pdf.show('F2', 9, 44, y, ln)}")
                y -= 13
        for row in _table_cells(tbl.get("rows") or []):
            row_str = " | ".join(row)
            for idx, ln in enumerate(_wrap_text(row_str, 92)):
                ensure_space(13)
                prefix = "  " if idx > 0 else ""
                cur_cmds.append(f"0.15 0.16 0.18 rg {pdf.show('F1', 9, 44, y, prefix + ln)}")
                y -= 12
        y -= 10

    pages_cmds.append(cur_cmds)
    return _assemble_pdf(title, provenance, pages_cmds, pdf)
