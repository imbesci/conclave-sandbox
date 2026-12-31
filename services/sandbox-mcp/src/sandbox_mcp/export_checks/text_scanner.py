from __future__ import annotations

from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.limits import _SCAN_OVERLAP_BYTES
from sandbox_mcp.export_checks.markup import (
    _AGREED_MARKUP_RE,
    _FAST_QTAG_RE,
    _FAST_SIMPLE_TAG_RE,
    _HTML_MARKUP_RE,
    _MAX_OPEN_TOKEN_CARRY,
    _STATELESS_MARKUP_RE,
    _XML_MARKUP_RE,
    _compress_open_html,
    _compress_open_xml,
    _strip_markup,
)
from sandbox_mcp.export_checks.text_boundaries import (
    _CDATA_DELIM_RE,
    _safe_html_unescape,
    _split_boundary_carry,
    _split_entity_carry,
)


class _IncrementalTextScanner:
    """H-2 + M-3 + L-2 + L-4: Strictly linear O(N) hybrid C-regex + `find` incremental raw + entity + XML/HTML-tag scanner."""

    def __init__(self, encoding: str, *, extra_regex: str = "", byte_offset: int = 0) -> None:
        self._enc = encoding
        self._extra = extra_regex
        self._skip = byte_offset
        self._align = (
            4
            if encoding.lower().startswith("utf-32")
            else (2 if encoding.lower().startswith("utf-16") else 1)
        )
        self._leftover = b""
        self._boundary_carry = ""
        self._simple_in_tag = False
        self._xml_open = ""
        self._html_open = ""
        self._views: list[tuple[str, str]] = [("", "")] * 5

    def _strip_simple_linear(self, text_chunk: str) -> str:
        work = text_chunk
        if self._simple_in_tag:
            gt = work.find(">")
            if gt == -1:
                return ""
            self._simple_in_tag = False
            work = work[gt + 1 :]
        if "<" not in work:
            return work
        last_gt = work.rfind(">")
        if last_gt == -1:
            lt = work.find("<")
            self._simple_in_tag = True
            return work[:lt]
        head = _FAST_SIMPLE_TAG_RE.sub("", work[: last_gt + 1])
        tail = work[last_gt + 1 :]
        lt_tail = tail.find("<")
        if lt_tail != -1:
            self._simple_in_tag = True
            tail = tail[:lt_tail]
        return head + tail

    def _strip_xml(self, text_chunk: str) -> str:
        out, token = _strip_markup(_XML_MARKUP_RE, self._xml_open, text_chunk)
        self._xml_open = token if len(token) <= _MAX_OPEN_TOKEN_CARRY else _compress_open_xml(token)
        return out

    def _strip_html(self, text_chunk: str) -> str:
        out, token = _strip_markup(_HTML_MARKUP_RE, self._html_open, text_chunk)
        self._html_open = token if len(token) <= _MAX_OPEN_TOKEN_CARRY else _compress_open_html(token)
        return out

    @staticmethod
    def _strip_stateless(text: str) -> str:
        last_close = max(text.rfind("-->"), text.rfind("--!>"))
        cut = text.find("<!--", last_close + 1)
        if cut == -1:
            return _STATELESS_MARKUP_RE.sub("", text)
        return _STATELESS_MARKUP_RE.sub("", text[:cut]) + _FAST_QTAG_RE.sub("", text[cut:])

    def _strip_quote_aware(self, plain: str, as_written: str) -> tuple[str, str, str]:
        """Return the stateless, XML, and HTML5 renderings of one chunk."""
        if not self._xml_open and not self._html_open and plain is as_written:
            first_lt = plain.find("<")
            if first_lt == -1:
                return plain, plain, plain
            if _AGREED_MARKUP_RE.match(plain, first_lt) is not None:
                agreed = _AGREED_MARKUP_RE.sub("", plain)
                if "<" not in agreed:
                    return agreed, agreed, agreed
        return self._strip_stateless(plain), self._strip_xml(plain), self._strip_html(as_written)

    def feed_text(self, text_chunk: str, *, final: bool = False) -> str | None:
        if self._boundary_carry:
            text_chunk = self._boundary_carry + text_chunk
            self._boundary_carry = ""
        if not final:
            text_chunk, self._boundary_carry = _split_boundary_carry(text_chunk)
            last_lt = text_chunk.rfind("<")
            if (
                last_lt != -1
                and len(text_chunk) - last_lt <= _SCAN_OVERLAP_BYTES
                and not _STATELESS_MARKUP_RE.match(text_chunk, last_lt)
            ):
                self._boundary_carry = text_chunk[last_lt:] + self._boundary_carry
                text_chunk = text_chunk[:last_lt]
            if not text_chunk:
                return None

        plain = text_chunk
        if "<![CDATA[" in text_chunk or "]]>" in text_chunk:
            plain = _CDATA_DELIM_RE.sub("", text_chunk)

        rendered = (
            plain,
            self._strip_simple_linear(plain),
            *self._strip_quote_aware(plain, text_chunk),
        )
        done: list[tuple[tuple[str, str], str, tuple[str, str]]] = []
        for i, text in enumerate(rendered):
            state = self._views[i]
            seen = next((d for d in done if d[0] == state and d[1] == text), None)
            if seen is not None:
                self._views[i] = seen[2]
                continue
            carry, entity = state
            body, entity = (entity + text, "") if final else _split_entity_carry(entity + text)
            if body:
                window = carry + _safe_html_unescape(body)
                blocked = _scan_export(window.encode("utf-8", errors="ignore"), extra_regex=self._extra)
                if blocked:
                    return blocked
                carry = window[-_SCAN_OVERLAP_BYTES:]
            self._views[i] = (carry, entity)
            done.append((state, text, self._views[i]))
        return None

    def finish(self) -> str | None:
        """Scan whatever is still held back at the end of the input (partial markup, entities, the last tag)."""
        if self._boundary_carry or any(entity for _, entity in self._views):
            return self.feed_text("", final=True)
        return None

    def feed(self, raw_chunk: bytes) -> str | None:
        if not raw_chunk:
            return None
        if self._skip:
            if len(raw_chunk) <= self._skip:
                self._skip -= len(raw_chunk)
                return None
            raw_chunk = raw_chunk[self._skip :]
            self._skip = 0
        buf = self._leftover + raw_chunk
        if self._align > 1:
            rem = len(buf) % self._align
            if rem:
                self._leftover = buf[-rem:]
                buf = buf[:-rem]
            else:
                self._leftover = b""
        if not buf:
            return None
        return self.feed_text(buf.decode(self._enc, errors="ignore"))
