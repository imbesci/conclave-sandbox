from __future__ import annotations

import threading
from typing import Any

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.limits import _SCAN_CHUNK_BYTES, _SCAN_OVERLAP_BYTES, _XML_ENC_RE
from sandbox_mcp.export_checks.text_scanner import _IncrementalTextScanner
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer

_UNSAFE_XML_CODECS = frozenset(
    {
        "undefined",
        "idna",
        "punycode",
        "unicode_escape",
        "unicode-escape",
        "raw_unicode_escape",
        "raw-unicode-escape",
        "hex",
        "hex_codec",
        "base64",
        "base64_codec",
        "bz2",
        "bz2_codec",
        "zlib",
        "zlib_codec",
        "uu",
        "uu_codec",
        "quopri",
        "quopri_codec",
        "rot_13",
        "rot13",
    }
)


def _is_safe_text_encoding(enc_name: str) -> bool:
    """L-3: Validate an untrusted XML `encoding="..."` attribute before decoding so `undefined`, `idna`, `punycode`,
    and bytes-to-bytes codecs (`hex`) never raise `UnicodeError` or stall."""
    import codecs

    low = enc_name.strip().lower().replace("-", "_")
    if not low or low in _UNSAFE_XML_CODECS or enc_name.strip().lower() in _UNSAFE_XML_CODECS:
        return False
    try:
        ci = codecs.lookup(enc_name)
        if not getattr(ci, "_is_text_encoding", True):
            return False
        b"a".decode(enc_name, errors="ignore")
    except (LookupError, UnicodeError, TypeError, ValueError):
        return False
    return True


def _scan_stream_normalized(
    stream: Any,
    *,
    cap: int,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> tuple[str | None, int, bool]:
    """Single-pass O(1)-RAM DLP scan of a binary stream (e.g. 58 MB `.csv.gz` or tar CSV member, M-3, L-3, L-4).

    Returns `(blocked_msg, bytes_read, saw_zip_eocd)` without materializing the stream in RAM.
    """
    read_total = 0
    raw_carry = b""
    tail_buf = ZipTailBuffer()
    scanners: list[_IncrementalTextScanner] = []
    init_done = False
    has_wide_bom = False
    utf8_added = False
    nul_added = False
    while True:
        _check_server_abort(deadline, cancel_event)
        room = cap - read_total
        chunk = stream.read(min(_SCAN_CHUNK_BYTES, max(0, room) + 1))
        if not chunk:
            break
        read_total += len(chunk)
        if read_total > cap:
            return "export refused: deliverable exceeds decompressed size limit", read_total, False
        blocked = _scan_export(raw_carry + chunk, extra_regex=extra_regex)
        if blocked:
            return blocked, read_total, False
        prev_raw_carry = raw_carry
        raw_carry = chunk[-_SCAN_OVERLAP_BYTES:]
        tail_buf.push(chunk)

        if not init_done:
            init_done = True
            if chunk[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
                has_wide_bom = True
                enc = "utf-32-le" if chunk[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
                scanners.append(_IncrementalTextScanner(enc, extra_regex=extra_regex, byte_offset=4))
            elif chunk[:2] in (b"\xff\xfe", b"\xfe\xff"):
                has_wide_bom = True
                enc = "utf-16-le" if chunk[:2] == b"\xff\xfe" else "utf-16-be"
                scanners.append(_IncrementalTextScanner(enc, extra_regex=extra_regex, byte_offset=2))
            else:
                m_enc = _XML_ENC_RE.search(chunk[:256])
                if m_enc:
                    enc_name = m_enc.group(1).decode("ascii", errors="ignore")
                    if (
                        enc_name
                        and enc_name.lower() not in ("utf-8", "utf8", "ascii")
                        and _is_safe_text_encoding(enc_name)
                    ):
                        scanners.append(_IncrementalTextScanner(enc_name, extra_regex=extra_regex))
        new_scanners: list[_IncrementalTextScanner] = []
        if not utf8_added and not has_wide_bom and (b"&" in chunk or b"<" in chunk):
            utf8_added = True
            new_scanners.append(_IncrementalTextScanner("utf-8", extra_regex=extra_regex))
        if not nul_added and b"\x00" in chunk and not any(s._enc.startswith("utf-32") for s in scanners):
            nul_added = True
            for off in (0, 1):
                for enc in ("utf-16-le", "utf-16-be"):
                    new_scanners.append(
                        _IncrementalTextScanner(enc, extra_regex=extra_regex, byte_offset=off)
                    )
        for nsc in new_scanners:
            if prev_raw_carry:
                blocked = nsc.feed(prev_raw_carry)
                if blocked:
                    return blocked, read_total, False
            scanners.append(nsc)
        for sc in scanners:
            blocked = sc.feed(chunk)
            if blocked:
                return blocked, read_total, False
    for sc in scanners:
        blocked = sc.finish()
        if blocked:
            return blocked, read_total, False
    return None, read_total, tail_buf.has_eocd()
