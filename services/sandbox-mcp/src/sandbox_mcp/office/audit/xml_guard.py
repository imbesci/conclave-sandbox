from __future__ import annotations

import codecs
import re
import threading
from typing import Any

from sandbox_mcp.office.audit.streams import _check_audit_abort
from sandbox_mcp.office.sanitizing.relationships import _local_name
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer

_MAX_XML_TAG_BYTES = 131_072


_MAX_XML_DECL_BYTES = 8_192


_XML_DTD_RE = re.compile(rb"<!\s*(?:doctype|entity)\b", re.IGNORECASE)


_XML_DECL_ENC_RE = re.compile(rb"""\bencoding\s*=\s*["']([^"']{1,40})["']""", re.IGNORECASE)


_ALLOWED_XML_ENCODINGS = frozenset(
    {
        "utf-8",
        "utf8",
        "ascii",
        "us-ascii",
        "utf-16",
        "utf16",
        "utf-16le",
        "utf-16be",
        "utf-16-le",
        "utf-16-be",
    }
)


_XML_QUOTE_DELIM_RE = re.compile(rb"""["'>]""")


_MAX_DISTINCT_XML_TAGS = 2_048


_MAX_DISTINCT_XML_ATTRS = 4_096


_MAX_DISTINCT_XML_NS = 256


_MAX_XML_NS_PREFIX_LEN = 256


_MAX_XML_NS_URI_LEN = 4_096


_MAX_XML_NAME_LEN = 1_024


_MAX_XML_PIS = 10_000


_MAX_ODF_MANIFEST_DOCTYPE_BYTES = 512


_ODF_MANIFEST_DOCTYPE_RE = re.compile(
    rb"""<!DOCTYPE\s+manifest:manifest\s+PUBLIC\s+"""
    rb"""(?:"-//OpenOffice\.org//DTD Manifest 1\.0//EN"|'-//OpenOffice\.org//DTD Manifest 1\.0//EN')\s+"""
    rb"""(?:"Manifest\.dtd"|'Manifest\.dtd')\s*>"""
)


class _SafeXmlGuardStream:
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


def _check_xml_name_len(raw_name: Any) -> None:
    """H-1: Bound every element/attribute name libxml2 interns, so 49k-character names cannot bloat its `xmlDict`."""
    if not isinstance(raw_name, str):
        return
    if (
        len(raw_name) > _MAX_XML_NS_URI_LEN + _MAX_XML_NAME_LEN + 2
        or len(_local_name(raw_name)) > _MAX_XML_NAME_LEN
    ):
        raise ValueError("oversized XML name")


def _record_xml_ns(
    ns_pair: tuple[str, str],
    seen_ns_prefixes: set[str],
    seen_ns_uris: set[str],
    *,
    cap: int = _MAX_DISTINCT_XML_NS,
) -> None:
    """H-1: Enforce strict bounds on distinct XML namespace prefixes & URIs so libxml2's per-thread `xmlDict`
    cannot leak memory permanently across repeated exports on one event loop."""
    prefix, ns_uri = ns_pair
    if len(prefix) > _MAX_XML_NS_PREFIX_LEN or len(ns_uri) > _MAX_XML_NS_URI_LEN:
        raise ValueError("oversized XML namespace declaration")
    if prefix not in seen_ns_prefixes:
        seen_ns_prefixes.add(prefix)
        if len(seen_ns_prefixes) > cap:
            raise ValueError("excessive distinct XML namespace prefixes")
    if ns_uri not in seen_ns_uris:
        seen_ns_uris.add(ns_uri)
        if len(seen_ns_uris) > cap:
            raise ValueError("excessive distinct XML namespace URIs")
