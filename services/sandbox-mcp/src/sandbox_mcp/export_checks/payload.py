from __future__ import annotations

import bz2
import lzma
import zlib
from typing import Literal

from sandbox_mcp.export_checks.decompression import _STREAM_MAGIC


def _decompress_bounded(data: bytes, kind: Literal["gzip", "bz2", "xz"], cap: int) -> bytes | None:
    """Decompress EVERY concatenated gzip/bz2/xz stream up to `cap` bytes; None if it exceeds cap or is corrupt.

    Trailing non-stream bytes are not decompressed here: `_scan_payload` always scans the raw outer bytes."""
    out = bytearray()
    rest = data
    try:
        while rest.startswith(_STREAM_MAGIC[kind]):
            room = cap - len(out) + 1
            if kind == "gzip":
                dec = zlib.decompressobj(16 + zlib.MAX_WBITS)
                out.extend(dec.decompress(rest, room))
            elif kind == "bz2":
                dec = bz2.BZ2Decompressor()
                out.extend(dec.decompress(rest, max_length=room))
            else:
                dec = lzma.LZMADecompressor()
                out.extend(dec.decompress(rest, max_length=room))
            if len(out) > cap:
                return None
            if not dec.eof:
                return None
            rest = dec.unused_data.lstrip(b"\x00")
        if rest:
            return None
        return bytes(out)
    except (zlib.error, OSError, EOFError, lzma.LZMAError):
        return None
