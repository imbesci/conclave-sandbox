from __future__ import annotations

import threading

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.limits import _SCAN_CHUNK_BYTES, _XML_ENC_RE
from sandbox_mcp.export_checks.text_scanner import _IncrementalTextScanner
from sandbox_mcp.export_checks.text_streams import _is_safe_text_encoding


def _scan_text_stream_xml_stripped(
    text_chunks_iter,
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Stream-scan non-overlapping decoded chunks across raw/entity, simple-tag, and quote/comment-aware views in O(N)."""
    scanner = _IncrementalTextScanner("utf-8", extra_regex=extra_regex)
    for text_chunk in text_chunks_iter:
        _check_server_abort(deadline, cancel_event)
        blocked = scanner.feed_text(text_chunk)
        if blocked:
            return blocked
    return scanner.finish()


def _iter_decoded_chunks(
    data: bytes,
    encoding: str,
    *,
    byte_offset: int = 0,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
):
    """Yield strictly NON-OVERLAPPING decoded chunks (chunk-boundary stitching is handled by `carry` alone!)."""
    step = _SCAN_CHUNK_BYTES
    n = len(data)
    pos = byte_offset
    is_utf16 = encoding.lower().startswith("utf-16")
    is_utf32 = encoding.lower().startswith("utf-32")
    align = 4 if is_utf32 else (2 if is_utf16 else 1)
    while pos < n:
        _check_server_abort(deadline, cancel_event)
        end = min(n, pos + step)
        if align > 1 and end < n:
            end -= (end - byte_offset) % align
        chunk = data[pos:end]
        if align > 1:
            rem = len(chunk) % align
            if rem:
                chunk = chunk[:-rem]
        if chunk:
            yield chunk.decode(encoding, errors="ignore")
        if end <= pos:
            break
        pos = end


def _scan_export_normalized(
    data: bytes,
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Streaming, memory-bounded O(N) DLP scanner honoring deadline/cancel across raw bytes, declared/UTF-8/UTF-16/UTF-32
    encodings, XML numeric/named entities, and arbitrary-length XML tag stripping (H-2, H4, N3, N7)."""
    if not data:
        return None
    _check_server_abort(deadline, cancel_event)
    blocked = _scan_export(data, extra_regex=extra_regex)
    if blocked:
        return blocked

    if data[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
        enc = "utf-32-le" if data[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded_chunks(data, enc, byte_offset=4, deadline=deadline, cancel_event=cancel_event),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        enc = "utf-16-le" if data[:2] == b"\xff\xfe" else "utf-16-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded_chunks(data, enc, byte_offset=2, deadline=deadline, cancel_event=cancel_event),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )

    m_enc = _XML_ENC_RE.search(data[:256])
    if m_enc:
        enc_name = m_enc.group(1).decode("ascii", errors="ignore")
        if (
            enc_name
            and enc_name.lower() not in ("utf-8", "utf8", "ascii")
            and _is_safe_text_encoding(enc_name)
        ):
            try:
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded_chunks(data, enc_name, deadline=deadline, cancel_event=cancel_event),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
            except (LookupError, UnicodeError, TypeError, ValueError):
                pass

    if b"&" in data or b"<" in data:
        blocked = _scan_text_stream_xml_stripped(
            _iter_decoded_chunks(data, "utf-8", deadline=deadline, cancel_event=cancel_event),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if blocked:
            return blocked

    if b"\x00" in data:
        for offset in (0, 1):
            for enc in ("utf-16-le", "utf-16-be"):
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded_chunks(
                        data, enc, byte_offset=offset, deadline=deadline, cancel_event=cancel_event
                    ),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
        if b"\x00\x00" in data:
            for offset in (0, 1, 2, 3):
                for enc in ("utf-32-le", "utf-32-be"):
                    blocked = _scan_text_stream_xml_stripped(
                        _iter_decoded_chunks(
                            data, enc, byte_offset=offset, deadline=deadline, cancel_event=cancel_event
                        ),
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if blocked:
                        return blocked
    return None
