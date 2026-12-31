from __future__ import annotations

import threading

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.limits import _SCAN_CHUNK_BYTES, _XML_ENC_RE
from sandbox_mcp.export_checks.text_streams import _is_safe_text_encoding
from sandbox_mcp.export_checks.xml_text import _scan_text_stream_xml_stripped


def _scan_bytes_decoded_views(
    raw: bytes,
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Run UTF-32/UTF-16/XML-encoding/UTF-8 markup-stripped DLP checks over an already-decompressed entry."""
    if not raw:
        return None
    first_chunk = raw[:512]
    has_xml_or_ent = b"&" in raw or b"<" in raw
    has_nul = b"\x00" in raw

    def _iter_decoded(enc: str, *, byte_offset: int = 0):
        align = 4 if enc.lower().startswith("utf-32") else (2 if enc.lower().startswith("utf-16") else 1)
        leftover = b""
        pos = byte_offset
        n = len(raw)
        while pos < n:
            _check_server_abort(deadline, cancel_event)
            raw_c = raw[pos : pos + _SCAN_CHUNK_BYTES]
            pos += _SCAN_CHUNK_BYTES
            buf = leftover + raw_c
            if align > 1:
                rem = len(buf) % align
                if rem:
                    leftover = buf[-rem:]
                    buf = buf[:-rem]
                else:
                    leftover = b""
            if buf:
                yield buf.decode(enc, errors="ignore")

    if first_chunk[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
        bom_enc = "utf-32-le" if first_chunk[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded(bom_enc, byte_offset=4),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
    if first_chunk[:2] in (b"\xff\xfe", b"\xfe\xff"):
        bom_enc = "utf-16-le" if first_chunk[:2] == b"\xff\xfe" else "utf-16-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded(bom_enc, byte_offset=2),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
    m_enc = _XML_ENC_RE.search(first_chunk[:256])
    if m_enc:
        enc_name = m_enc.group(1).decode("ascii", errors="ignore")
        if (
            enc_name
            and enc_name.lower() not in ("utf-8", "utf8", "ascii")
            and _is_safe_text_encoding(enc_name)
        ):
            try:
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded(enc_name),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
            except (LookupError, UnicodeError, TypeError, ValueError):
                pass
    if has_xml_or_ent:
        blocked = _scan_text_stream_xml_stripped(
            _iter_decoded("utf-8"),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if blocked:
            return blocked
    if has_nul:
        for offset in (0, 1):
            for enc in ("utf-16-le", "utf-16-be"):
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded(enc, byte_offset=offset),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
        if b"\x00\x00" in raw:
            for offset in (0, 1, 2, 3):
                for enc in ("utf-32-le", "utf-32-be"):
                    blocked = _scan_text_stream_xml_stripped(
                        _iter_decoded(enc, byte_offset=offset),
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if blocked:
                        return blocked
    return None
