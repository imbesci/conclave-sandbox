from __future__ import annotations

import codecs
import html as html_mod
import re
import threading
from collections.abc import Callable
from typing import Any

from sandbox_mcp.office.audit.streams import _check_audit_abort
from sandbox_mcp.office.audit.xml_guard_limits import _MAX_XML_TAG_BYTES

_XML_MISC_RE = re.compile(r"(?:[\ufeff \t\r\n]++|<!--(?:[^-]++|-(?!->))*+-->|<\?(?:[^?]++|\?(?!>))*+\?>)*+")


_FLAT_ODF_MARKERS = ("urn:oasis:names:tc:opendocument", "application/vnd.oasis.opendocument")


_XML_QUOTED = r""""[^"]*+"|'[^']*+'"""


_XML_DOCTYPE_RE = re.compile(
    rf"""<!DOCTYPE(?:[^"'\[>]++|{_XML_QUOTED})*+"""
    rf"""(?:\[(?:[^"'\]<]++|{_XML_QUOTED}|<!--(?:[^-]++|-(?!->))*+-->|<\?(?:[^?]++|\?(?!>))*+\?>|<(?!!--|\?))*+\]\s*+)?+>""",
    re.IGNORECASE,
)


_XML_START_TAG_RE = re.compile(rf"""<(?:[^"'>]++|{_XML_QUOTED})*+>""")


_XML_ROOT_NAME_RE = re.compile(r"<(?:[^\s/>:]*:)?([^\s/>:]*)")


_LEADING_ZERO_CHARREF_RE = re.compile(r"&#([xX]?)0+(?=[0-9A-Fa-f])")


_XML_ENTITY_REF_RE = re.compile(r"&(?!amp;|lt;|gt;|quot;|apos;|#)[^\s;&]+;")


class FlatOdfDetector:
    """L-5: Incremental flat OpenDocument detector: O(N) time, O(1) RAM, any chunking.

    Skips whitespace, comments, PIs, and a DOCTYPE of ANY length, then decides from the root start tag alone.
    `feed` returns `True`/`False` once decided and `None` while still inside the prolog."""

    __slots__ = ("_buf", "_dec", "_has_subset_decl", "_head", "_mode", "result")

    def __init__(self) -> None:
        self.result: bool | None = None
        self._head: bytes | None = b""
        self._dec: Any = None
        self._buf = ""
        self._mode = "prolog"
        self._has_subset_decl = False

    def _start_decoder(self, head: bytes) -> bytes:
        enc = "latin-1"
        if head.startswith(b"\xef\xbb\xbf"):
            head = head[3:]
        elif head[:2] == b"\xff\xfe" or (len(head) >= 2 and head[0] in b"<\t\r\n " and head[1] == 0):
            enc = "utf-16-le"
        elif head[:2] == b"\xfe\xff" or (len(head) >= 2 and head[0] == 0 and head[1] in b"<\t\r\n "):
            enc = "utf-16-be"
        self._dec = codecs.getincrementaldecoder(enc)(errors="replace")
        return head

    def feed(self, chunk: bytes) -> bool | None:
        if self.result is not None or not chunk:
            return self.result
        if self._head is not None:
            chunk = self._head + chunk
            if len(chunk) < 4:
                self._head = chunk
                return None
            self._head = None
            chunk = self._start_decoder(chunk)
        self._buf += self._dec.decode(chunk)
        self.result = self._advance(final=False)
        return self.result

    def finish(self) -> bool:
        """Decide at end of input (a truncated root tag is still inspected)."""
        if self.result is None:
            if self._head:
                self._buf += self._start_decoder(self._head).decode("latin-1")
                self._head = None
            self.result = bool(self._advance(final=True))
        return self.result

    def _advance(self, *, final: bool) -> bool | None:
        while True:
            if self._mode in ("comment", "pi"):
                closer = "-->" if self._mode == "comment" else "?>"
                end = self._buf.find(closer)
                if end == -1:
                    self._buf = self._buf[1 - len(closer) :]
                    return None
                self._buf = self._buf[end + len(closer) :]
                self._mode = "prolog"
            misc = _XML_MISC_RE.match(self._buf)
            buf = self._buf = self._buf[misc.end() if misc else 0 :]
            if not buf:
                return None
            if buf[0] != "<":
                return False
            if not final and len(buf) < 9 and (len(buf) < 2 or buf[1] == "!"):
                return None
            if buf.startswith("<!--"):
                self._buf = buf[4:]
                self._mode = "comment"
            elif buf.startswith("<?"):
                self._buf = buf[2:]
                self._mode = "pi"
            elif buf[:9].lower() == "<!doctype":
                decl = _XML_DOCTYPE_RE.match(buf)
                if decl is None:
                    return True if len(buf) > _MAX_XML_TAG_BYTES else None
                text = decl.group(0)
                if any(mark in text.lower() for mark in _FLAT_ODF_MARKERS):
                    return True
                self._has_subset_decl = self._has_subset_decl or "<!ENTITY" in text or "<!ATTLIST" in text
                self._buf = buf[decl.end() :]
            elif buf[1:2].isalpha() or buf[1:2] in ("_", ":") or buf[1:2] > "\x7f":
                return self._decide_root(buf, final=final)
            else:
                return False

    def _decide_root(self, buf: str, *, final: bool) -> bool | None:
        m = _XML_START_TAG_RE.match(buf)
        if m is None and not final and len(buf) <= _MAX_XML_TAG_BYTES:
            return None
        tag = m.group(0) if m is not None else buf
        plain = html_mod.unescape(_LEADING_ZERO_CHARREF_RE.sub(r"&#\1", tag)) if "&#" in tag else tag
        if any(mark in plain.lower() for mark in _FLAT_ODF_MARKERS):
            return True
        name = _XML_ROOT_NAME_RE.match(tag)
        if name is None or name.group(1).lower() != "document":
            return False
        return m is None or self._has_subset_decl or _XML_ENTITY_REF_RE.search(tag) is not None


def looks_like_flat_odf_bytes(raw: bytes) -> bool:
    """M-4 + L-3 + L-5: Detect flat OpenDocument XML (`.fods`, `.fodt`, `.fodp`, `.fodg`, or renamed `.xml`) in UTF-8 or
    UTF-16 behind a prolog of any length. Pass the FULL payload: ordinary files are decided within the first 4 KB."""
    det = FlatOdfDetector()
    pos, step = 0, 4_096
    while pos < len(raw):
        if det.feed(raw[pos : pos + step]) is not None:
            break
        pos, step = pos + step, 262_144
    return det.finish()


def stream_looks_like_flat_odf(
    head: bytes,
    stream: Any,
    *,
    on_chunk: Callable[[bytes], None] | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> bool:
    """L-5: Streaming counterpart of `looks_like_flat_odf_bytes`: `head` is what the caller already read from `stream`.

    Reads only as far as needed to reach the root tag and hands every extra chunk to `on_chunk`, so callers can keep
    their size budget, tail window, or a replay copy exact."""
    det = FlatOdfDetector()
    det.feed(head)
    while det.result is None:
        _check_audit_abort(deadline, cancel_event)
        chunk = stream.read(65_536)
        if not chunk:
            break
        if on_chunk is not None:
            on_chunk(chunk)
        det.feed(chunk)
    return det.finish()
