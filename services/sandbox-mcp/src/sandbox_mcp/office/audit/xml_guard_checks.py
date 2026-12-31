from __future__ import annotations

import codecs

from sandbox_mcp.office.audit.xml_guard_limits import (
    _ALLOWED_XML_ENCODINGS,
    _MAX_ODF_MANIFEST_DOCTYPE_BYTES,
    _MAX_XML_DECL_BYTES,
    _ODF_MANIFEST_DOCTYPE_RE,
    _XML_DECL_ENC_RE,
    _XML_DTD_RE,
)


class XmlGuardChecks:
    def _decode_for_scan(self, chunk: bytes, *, final: bool = False) -> bytes:
        """H-1: Detect XML encoding strictly from the first 4 bytes (matching XML 1.0 Appendix F / libxml2
        `xmlDetectCharEncoding`!), NEVER by counting NULs in 64 bytes (which disagrees with libxml2 on
        `<?a \\u0100...` UTF-16LE bombs!), and reject NUL bytes in non-UTF-16 streams."""
        if not self._stream_init:
            self._init_buf.extend(chunk)
            if not final and len(self._init_buf) < 4:
                return b""
            data = bytes(self._init_buf)
            self._init_buf.clear()
            self._stream_init = True
            h4 = data[:4]
            if h4 in (
                b"\x00\x00\xfe\xff",
                b"\xff\xfe\x00\x00",
                b"\x00\x00\xff\xfe",
                b"\xfe\xff\x00\x00",
                b"\x00\x00\x00<",
                b"<\x00\x00\x00",
                b"\x00\x00<\x00",
                b"\x00<\x00\x00",
                b"\x4c\x6f\xa7\x94",
            ):
                raise ValueError("unsupported XML encoding")
            if data[:2] == b"\xff\xfe":
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-le")(errors="replace")
                chunk = data[2:]
            elif data[:2] == b"\xfe\xff":
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-be")(errors="replace")
                chunk = data[2:]
            elif (
                h4 == b"<\x00?\x00"
                or (len(h4) >= 4 and h4[0] != 0 and h4[1] == 0 and h4[2] != 0 and h4[3] == 0)
                or (len(h4) >= 2 and h4[0] in b"<\t\r\n " and h4[1] == 0)
            ):
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-le")(errors="replace")
                chunk = data
            elif (
                h4 == b"\x00<\x00?"
                or (len(h4) >= 4 and h4[0] == 0 and h4[1] != 0 and h4[2] == 0 and h4[3] != 0)
                or (len(h4) >= 2 and h4[0] == 0 and h4[1] in b"<\t\r\n ")
            ):
                self._utf16_dec = codecs.getincrementaldecoder("utf-16-be")(errors="replace")
                chunk = data
            else:
                chunk = data
        if self._utf16_dec is not None:
            return self._utf16_dec.decode(chunk, final=final).encode("utf-8")
        if b"\x00" in chunk:
            raise ValueError("unsupported XML encoding")
        return chunk

    def _check_xml_encoding(self, raw_chunk: bytes, norm_bytes: bytes) -> None:
        """L-1: Inspect the full `<?xml ...?>` declaration (up to 8 KB) so 300+ spaces before `encoding="UTF-7"`
        can NEVER bypass the UTF-8/ASCII/UTF-16 encoding allowlist!"""
        if self._checked_enc:
            return
        if not self._enc_buf and raw_chunk[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
            raise ValueError("unsupported XML encoding")
        self._enc_buf.extend(norm_bytes)
        buf = bytes(self._enc_buf).lstrip(b"\xef\xbb\xbf\xff\xfe \t\r\n")
        if not buf:
            if len(self._enc_buf) > _MAX_XML_DECL_BYTES:
                self._checked_enc = True
                self._enc_buf.clear()
            return
        if not buf.startswith(b"<?xml"):
            if len(buf) >= 5 or not b"<?xml".startswith(buf):
                self._checked_enc = True
                self._enc_buf.clear()
            return
        end_pi = buf.find(b"?>")
        if end_pi == -1:
            if len(buf) > _MAX_XML_DECL_BYTES:
                raise ValueError("oversized XML declaration")
            return
        decl = buf[:end_pi]
        m_enc = _XML_DECL_ENC_RE.search(decl)
        if m_enc is not None:
            enc_val = m_enc.group(1).decode("ascii", errors="ignore").strip().lower()
            if enc_val not in _ALLOWED_XML_ENCODINGS:
                raise ValueError(f"unsupported XML encoding: {enc_val}")
        self._checked_enc = True
        self._enc_buf.clear()

    def _check_dtd(self, norm_bytes: bytes) -> None:
        """Reject DTD markup, consuming at most one exact OASIS manifest DOCTYPE when the caller allowed it (L-2)."""
        win = self._dtd_carry + norm_bytes
        m = _XML_DTD_RE.search(win) if b"<!" in win else None
        if m is not None and self._manifest_doctype_ok:
            decl = _ODF_MANIFEST_DOCTYPE_RE.match(win, m.start())
            if decl is not None:
                self._manifest_doctype_ok = False
                win = win[decl.end() :]
                m = _XML_DTD_RE.search(win)
            else:
                partial = win[m.start() :]
                if len(partial) <= _MAX_ODF_MANIFEST_DOCTYPE_BYTES and not any(
                    c in partial for c in (b">", b"[")
                ):
                    self._dtd_carry = partial
                    return
        if m is not None:
            raise ValueError("disallowed XML DOCTYPE or ENTITY declaration")
        self._dtd_carry = win[-24:]
