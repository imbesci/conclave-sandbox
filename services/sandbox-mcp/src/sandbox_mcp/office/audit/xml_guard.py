from __future__ import annotations

import threading
from typing import Any

from sandbox_mcp.office.audit.streams import _check_audit_abort
from sandbox_mcp.office.audit.xml_guard_checks import XmlGuardChecks
from sandbox_mcp.office.audit.xml_guard_limits import (
    _MAX_DISTINCT_XML_NS,
    _MAX_XML_PIS,
    _MAX_XML_TAG_BYTES,
    _XML_QUOTE_DELIM_RE,
)
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer


class _SafeXmlGuardStream(XmlGuardChecks):
    """H-2 / H-3 / L-1 / L-3: Pre-lxml streaming byte guard that:
    1) restricts XML encodings across the FULL `<?xml ...?>` declaration (even after 300+ spaces, L-1),
    2) rejects `<!DOCTYPE`/`<!ENTITY` declarations (except ONE exact OASIS manifest DOCTYPE when
       `allow_odf_manifest_doctype` is set for an ODF package's `META-INF/manifest.xml`, L-2),
    3) enforces quote-aware forward comment/CDATA/PI/tag-length bounds <= 128 KB (blocks `<!-- <![CDATA[ --><c a0=">"...`
       H-2 bombs while allowing legitimate >128 KB comments/CDATA containing `<`, L-3!),
    4) caps processing instructions, whose targets libxml2 interns in its per-thread `xmlDict` (H-1),
    5) tracks `PK\\x05\\x06` for appended-ZIP polyglots and checks timeout/cancel."""

    def __init__(
        self,
        inner: Any,
        *,
        max_tag_bytes: int = _MAX_XML_TAG_BYTES,
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
        allow_odf_manifest_doctype: bool = False,
    ) -> None:
        self._inner = inner
        self._max_tag = max_tag_bytes
        self._deadline = deadline
        self._cancel = cancel_event
        self._checked_enc = False
        self._enc_buf = bytearray()
        self._stream_init = False
        self._init_buf = bytearray()
        self._utf16_dec: Any = None
        self._in_tag = False
        self._in_quote = b""
        self._in_comment = False
        self._in_cdata = False
        self._in_pi = False
        self._tag_len = 0
        self._tag_xmlns = 0
        self._tag_tail = b""
        self._open_carry = b""
        self._dtd_carry = b""
        self._manifest_doctype_ok = allow_odf_manifest_doctype
        self._pi_count = 0
        self._tail = ZipTailBuffer()
        self.saw_eocd = False

    def _advance_open_tag(self, buf: bytes, start: int) -> int:
        """Advance quote-aware open-tag state starting at `start` in `buf`; returns index after closing `>` or len(buf)."""
        pos = start
        n = len(buf)
        while pos < n and self._in_tag:
            if self._in_quote:
                qe = buf.find(self._in_quote, pos)
                if qe == -1:
                    self._tag_len += n - pos
                    if self._tag_len > self._max_tag:
                        raise ValueError("oversized XML tag")
                    return n
                self._tag_len += (qe + 1) - pos
                if self._tag_len > self._max_tag:
                    raise ValueError("oversized XML tag")
                self._in_quote = b""
                self._tag_tail = b""
                pos = qe + 1
            else:
                md = _XML_QUOTE_DELIM_RE.search(buf, pos)
                if md is None:
                    seg = buf[pos:n]
                    self._tag_len += n - pos
                    if self._tag_len > self._max_tag:
                        raise ValueError("oversized XML tag")
                    if b"xmlns" in seg or self._tag_tail:
                        self._tag_xmlns += (self._tag_tail + seg).count(b"xmlns")
                        if self._tag_xmlns > _MAX_DISTINCT_XML_NS:
                            raise ValueError("excessive XML namespace declarations")
                    self._tag_tail = seg[-4:]
                    return n
                end = md.end()
                seg = buf[pos:end]
                self._tag_len += end - pos
                if self._tag_len > self._max_tag:
                    raise ValueError("oversized XML tag")
                if b"xmlns" in seg or self._tag_tail:
                    self._tag_xmlns += (self._tag_tail + seg).count(b"xmlns")
                    if self._tag_xmlns > _MAX_DISTINCT_XML_NS:
                        raise ValueError("excessive XML namespace declarations")
                self._tag_tail = seg[-4:]
                ch = md.group(0)
                pos = end
                if ch == b">":
                    self._in_tag = False
                    self._tag_len = 0
                    self._tag_xmlns = 0
                    self._tag_tail = b""
                    return pos
                self._in_quote = ch
                self._tag_tail = b""
        return pos

    def _scan_states(self, norm_bytes: bytes) -> None:
        """H-2 + L-3 + M-4: Strictly O(N) forward state machine for comments, CDATA, PIs, and tags, caching the
        next `<!--`, `<![CDATA[`, and `<?` offsets so absent markers are never rescanned quadratically."""
        buf = self._open_carry + norm_bytes if self._open_carry else norm_bytes
        self._open_carry = b""
        n = len(buf)
        pos = 0
        next_cm = buf.find(b"<!--", 0)
        next_cd = buf.find(b"<![CDATA[", 0)
        next_pi = buf.find(b"<?", 0)
        while pos < n:
            if self._in_comment:
                ec = buf.find(b"-->", pos)
                if ec == -1:
                    if buf.endswith(b"--"):
                        self._open_carry = b"--"
                    elif buf.endswith(b"-"):
                        self._open_carry = b"-"
                    return
                self._in_comment = False
                pos = ec + 3
            elif self._in_cdata:
                ec = buf.find(b"]]>", pos)
                if ec == -1:
                    if buf.endswith(b"]]"):
                        self._open_carry = b"]]"
                    elif buf.endswith(b"]"):
                        self._open_carry = b"]"
                    return
                self._in_cdata = False
                pos = ec + 3
            elif self._in_pi:
                ec = buf.find(b"?>", pos)
                if ec == -1:
                    self._tag_len += n - pos
                    if self._tag_len > self._max_tag:
                        raise ValueError("oversized XML processing instruction")
                    if buf.endswith(b"?"):
                        self._open_carry = b"?"
                    return
                self._tag_len += (ec + 2) - pos
                if self._tag_len > self._max_tag:
                    raise ValueError("oversized XML processing instruction")
                self._in_pi = False
                self._tag_len = 0
                pos = ec + 2
            elif self._in_tag:
                pos = self._advance_open_tag(buf, pos)
                if self._in_tag:
                    return
            else:
                if next_cm != -1 and next_cm < pos:
                    next_cm = buf.find(b"<!--", pos)
                if next_cd != -1 and next_cd < pos:
                    next_cd = buf.find(b"<![CDATA[", pos)
                if next_pi != -1 and next_pi < pos:
                    next_pi = buf.find(b"<?", pos)
                if next_cm == -1 and next_cd == -1 and next_pi == -1:
                    last_lt = buf.rfind(b"<", pos)
                    if last_lt == -1:
                        return
                    tail = buf[last_lt:]
                    if len(tail) < 9 and (
                        b"<!--".startswith(tail) or b"<![CDATA[".startswith(tail) or b"<?".startswith(tail)
                    ):
                        self._open_carry = tail
                        return
                    self._in_tag = True
                    self._in_quote = b""
                    self._tag_len = 1
                    self._tag_xmlns = 0
                    self._tag_tail = b""
                    self._advance_open_tag(buf, last_lt + 1)
                    return

                lt = buf.find(b"<", pos)
                if lt == -1:
                    return
                rem = n - lt
                if rem < 9:
                    tail = buf[lt:]
                    if b"<!--".startswith(tail) or b"<![CDATA[".startswith(tail) or b"<?".startswith(tail):
                        self._open_carry = tail
                        return
                if buf[lt : lt + 4] == b"<!--":
                    self._in_comment = True
                    pos = lt + 4
                elif buf[lt : lt + 9] == b"<![CDATA[":
                    self._in_cdata = True
                    pos = lt + 9
                elif buf[lt : lt + 2] == b"<?":
                    self._pi_count += 1
                    if self._pi_count > _MAX_XML_PIS:
                        raise ValueError("excessive XML processing instructions")
                    self._in_pi = True
                    self._tag_len = 2
                    pos = lt + 2
                else:
                    self._in_tag = True
                    self._in_quote = b""
                    self._tag_len = 1
                    self._tag_xmlns = 0
                    self._tag_tail = b""
                    pos = self._advance_open_tag(buf, lt + 1)

    def read(self, size: int = -1) -> bytes:
        _check_audit_abort(self._deadline, self._cancel)
        req = 65_536 if (size is None or size <= 0) else min(size, 65_536)
        chunk = self._inner.read(req)
        if not chunk:
            if not self._stream_init and self._init_buf:
                norm_bytes = self._decode_for_scan(b"", final=True)
                if norm_bytes:
                    self._check_xml_encoding(norm_bytes, norm_bytes)
                    self._check_dtd(norm_bytes)
                    self._scan_states(norm_bytes)
            return b""
        if not self.saw_eocd:
            self._tail.push(chunk)
            self.saw_eocd = self._tail.has_eocd()
        norm_bytes = self._decode_for_scan(chunk)
        if norm_bytes:
            self._check_xml_encoding(chunk, norm_bytes)
            self._check_dtd(norm_bytes)
            self._scan_states(norm_bytes)
        return chunk
