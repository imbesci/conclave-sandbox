from __future__ import annotations

from sandbox_mcp.pptx_templates.xml_names import MAX_FONT_BYTES

_SFNT_MAGICS = (b"\x00\x01\x00\x00", b"OTTO", b"true", b"ttcf")


def validate_font_bytes(raw: bytes) -> str:
    """Validate an uploaded TrueType/OpenType (.ttf/.otf/.ttc) font file by size and sfnt magic.
    Returns the canonical file extension ('.ttf', '.otf', or '.ttc')."""
    if not raw or len(raw) > MAX_FONT_BYTES:
        raise ValueError(f"font file must be non-empty and at most {MAX_FONT_BYTES // 1_000_000} MB")
    if len(raw) < 12 or raw[:4] not in _SFNT_MAGICS:
        raise ValueError("unsupported font file; provide a valid TrueType (.ttf) or OpenType (.otf) font")
    if raw[:4] == b"OTTO":
        return ".otf"
    if raw[:4] == b"ttcf":
        return ".ttc"
    return ".ttf"
