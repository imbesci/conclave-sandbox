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

import hashlib
import io
import math
import unicodedata
import zlib
from pathlib import Path
from typing import Any

from .office import (
    DeliverableProvenance,
    create_docx,
    create_pptx,
    create_xlsx,
)
from .office import escape_spreadsheet_text as _escape_spreadsheet_text
from .office import is_safe_excel_formula as _is_safe_excel_formula
from .pptx_builder import shown_decimals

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


def _pdf_info(s: str) -> str:
    """A value for the document's properties, in Unicode where cp1252 can't write it."""
    s = unicodedata.normalize("NFC", s).translate(_PDF_ASCII_MAP)
    return f"({_pdf_escape(s)})" if _fits_helvetica(s) else f"<FEFF{s.encode('utf-16-be', errors='replace').hex().upper()}>"


def _fits_helvetica(s: str) -> bool:
    try:
        s.encode("cp1252")
    except UnicodeEncodeError:
        return False
    return True


class _WideFont:
    """DejaVu Sans, for text that Helvetica's 8-bit encoding has no room for. Only the letters used are embedded."""

    def __init__(self, filename: str) -> None:
        from fontTools.ttLib import TTFont

        self.path = Path(__file__).with_name("fonts") / filename
        self.font = TTFont(self.path, recalcTimestamp=False)
        self.cmap = self.font.getBestCmap()
        self.used: dict[int, str] = {}  # glyph id -> letter

    def encode(self, s: str) -> str:
        out = []
        for ch in s:
            gid = self.font.getGlyphID(self.cmap[ord(ch)])
            self.used.setdefault(gid, ch)
            out.append(f"{gid:04X}")
        return "".join(out)

    def objects(self, first_id: int) -> list[bytes]:
        """The font's PDF objects, numbered from ``first_id``, which is the one a page refers to."""
        from fontTools.subset import Options, Subsetter
        from fontTools.ttLib import TTFont

        scale = 1000 / self.font["head"].unitsPerEm
        metrics = self.font["hmtx"]
        widths = " ".join(f"{g} [{round(metrics[self.font.getGlyphName(g)][0] * scale)}]" for g in sorted(self.used))
        pairs = [f"<{g:04X}> <{ch.encode('utf-16-be').hex().upper()}>" for g, ch in sorted(self.used.items())]
        blocks = [pairs[i : i + 100] for i in range(0, len(pairs), 100)]
        to_unicode = (
            "/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Adobe-Identity-UCS def /CMapType 2 def\n"
            "1 begincodespacerange <0000> <FFFF> endcodespacerange\n"
            + "\n".join(f"{len(b)} beginbfchar\n" + "\n".join(b) + "\nendbfchar" for b in blocks)
            + "\nendcmap CMapName currentdict /CMap defineresource pop end end"
        ).encode("ascii")

        options = Options(retain_gids=True, notdef_outline=True, hinting=False, layout_features=[])
        options.drop_tables += ["FFTM"]
        subsetter = Subsetter(options)
        subsetter.populate(gids=sorted(self.used))
        small = TTFont(self.path, recalcTimestamp=False)
        subsetter.subset(small)
        buf = io.BytesIO()
        small.save(buf)
        raw = buf.getvalue()
        packed = zlib.compress(raw, 9)

        name = "CNCLVE+" + self.path.stem
        box = " ".join(str(round(getattr(self.font["head"], k) * scale)) for k in ("xMin", "yMin", "xMax", "yMax"))
        up, down = round(self.font["hhea"].ascent * scale), round(self.font["hhea"].descent * scale)
        n = first_id
        return [
            f"<< /Type /Font /Subtype /Type0 /BaseFont /{name} /Encoding /Identity-H /DescendantFonts [{n + 1} 0 R] "
            f"/ToUnicode {n + 4} 0 R >>".encode("ascii"),
            f"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /{name} /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) "
            f"/Supplement 0 >> /FontDescriptor {n + 2} 0 R /CIDToGIDMap /Identity /W [{widths}] >>".encode("ascii"),
            f"<< /Type /FontDescriptor /FontName /{name} /Flags 4 /FontBBox [{box}] /ItalicAngle 0 /Ascent {up} /Descent {down} "
            f"/CapHeight 729 /StemV 80 /FontFile2 {n + 3} 0 R >>".encode("ascii"),
            f"<< /Length {len(packed)} /Length1 {len(raw)} /Filter /FlateDecode >>\nstream\n".encode("ascii") + packed + b"\nendstream",
            f"<< /Length {len(to_unicode)} >>\nstream\n".encode("ascii") + to_unicode + b"\nendstream",
        ]


class _PdfText:
    """Writes text with Helvetica where that can show it, and with DejaVu Sans otherwise."""

    def __init__(self) -> None:
        self.wide: dict[str, _WideFont] = {}

    def show(self, font: str, size: float, x: float, y: float, text: str, *, must_show: bool = True) -> str:
        """The operators for one line of text; ``font`` is F1 (regular) or F2 (bold). Letters that can't be shown are an
        error, or "?" when not ``must_show``."""
        s = unicodedata.normalize("NFC", text).translate(_PDF_ASCII_MAP)
        if _fits_helvetica(s):
            return f"BT /{font} {size} Tf {x} {y} Td ({_pdf_escape(s)}) Tj ET"
        wide = "F3" if font == "F1" else "F4"
        face = self.wide.get(wide)
        if face is None:
            face = self.wide[wide] = _WideFont("DejaVuSans.ttf" if wide == "F3" else "DejaVuSans-Bold.ttf")
        kept, missing = [], []
        for ch in s:
            right_to_left = unicodedata.bidirectional(ch) in ("R", "AL")
            if ord(ch) in face.cmap and not right_to_left:
                kept.append(ch)
            elif unicodedata.category(ch)[0] in "LN" or right_to_left:
                missing.append(ch)
                kept.append("?")
            elif unicodedata.category(ch)[0] == "P":
                kept.append("?")
            # An emoji or an invisible mark is left out.
        if missing and must_show:
            raise ValueError(
                f"a PDF memo can't show {''.join(dict.fromkeys(missing))[:20]!r}: it has no letters for this script. "
                "Make a Word document (docx) instead"
            )
        # A little smaller, as its letters are wider and the lines are broken for Helvetica.
        return f"BT /{wide} {round(size * 0.86, 2)} Tf {x} {y} Td <{face.encode(''.join(kept))}> Tj ET"


def _table_cells(rows: list[Any]) -> list[list[str]]:
    """The rows of a table as text: numbers of one column with the same decimals, and "n/a" where there is no value."""
    table = [list(r) if isinstance(r, (list, tuple)) else [r] for r in rows]

    def missing(v: Any) -> bool:
        return v is None or (isinstance(v, float) and not math.isfinite(v)) or (isinstance(v, str) and not v.strip())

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
            return f"{v:.0f}" if 1900 <= v <= 2100 else f"{v:,.0f}"  # 2024 is most likely a year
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

    def _start_page(first: bool) -> tuple[list[str], int]:
        cmds: list[str] = []
        if first:
            cmds.append("0.118 0.247 0.620 rg 0 712 612 80 re f")
            cmds.append(f"1 1 1 rg {pdf.show('F2', 18, 40, 755, title[:80])}")
            cmds.append(
                f"0.82 0.88 0.98 rg {pdf.show('F1', 10, 40, 732, (subtitle or 'Investment Committee Memo · Conclave Verified')[:100])}"
            )
            cmds.append(f"0.42 0.45 0.50 rg {pdf.show('F1', 8, 40, 694, provenance.watermark[:120], must_show=False)}")
            return cmds, 668
        cmds.append("0.118 0.247 0.620 rg 0 756 612 36 re f")
        cmds.append(f"1 1 1 rg {pdf.show('F2', 11, 40, 770, title[:80] + ' (continued)')}")
        return cmds, 732

    def _finish_page(cmds: list[str], page_num: int, total_pages: int) -> bytes:
        footer = [
            "0.93 0.95 0.98 rg 36 28 540 36 re f",
            f"0.118 0.247 0.620 rg {pdf.show('F2', 8, 44, 50, provenance.watermark[:105], must_show=False)}",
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
                cur_cmds.append(
                    f"0.15 0.16 0.18 rg {pdf.show('F1', 9, 44, y, prefix + ln)}"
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
        objs.append(b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream")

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
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R /Info {info_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return out.getvalue()
