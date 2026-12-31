from __future__ import annotations

import io
import unicodedata
import zlib
from pathlib import Path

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
    return (
        f"({_pdf_escape(s)})"
        if _fits_helvetica(s)
        else f"<FEFF{s.encode('utf-16-be', errors='replace').hex().upper()}>"
    )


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

        self.path = Path(__file__).resolve().parents[1] / "fonts" / filename
        self.font = TTFont(self.path, recalcTimestamp=False)
        self.cmap = self.font.getBestCmap()
        self.used: dict[int, str] = {}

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
        widths = " ".join(
            f"{g} [{round(metrics[self.font.getGlyphName(g)][0] * scale)}]" for g in sorted(self.used)
        )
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
        box = " ".join(
            str(round(getattr(self.font["head"], k) * scale)) for k in ("xMin", "yMin", "xMax", "yMax")
        )
        up, down = round(self.font["hhea"].ascent * scale), round(self.font["hhea"].descent * scale)
        n = first_id
        return [
            f"<< /Type /Font /Subtype /Type0 /BaseFont /{name} /Encoding /Identity-H /DescendantFonts [{n + 1} 0 R] "
            f"/ToUnicode {n + 4} 0 R >>".encode("ascii"),
            f"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /{name} /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) "
            f"/Supplement 0 >> /FontDescriptor {n + 2} 0 R /CIDToGIDMap /Identity /W [{widths}] >>".encode(
                "ascii"
            ),
            f"<< /Type /FontDescriptor /FontName /{name} /Flags 4 /FontBBox [{box}] /ItalicAngle 0 /Ascent {up} /Descent {down} "
            f"/CapHeight 729 /StemV 80 /FontFile2 {n + 3} 0 R >>".encode("ascii"),
            f"<< /Length {len(packed)} /Length1 {len(raw)} /Filter /FlateDecode >>\nstream\n".encode("ascii")
            + packed
            + b"\nendstream",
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
        if missing and must_show:
            raise ValueError(
                f"a PDF memo can't show {''.join(dict.fromkeys(missing))[:20]!r}: it has no letters for this script. "
                "Make a Word document (docx) instead"
            )
        return f"BT /{wide} {round(size * 0.86, 2)} Tf {x} {y} Td <{face.encode(''.join(kept))}> Tj ET"
