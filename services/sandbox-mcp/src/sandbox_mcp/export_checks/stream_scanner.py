from __future__ import annotations

from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.decoded_views import (
    UTF16_VIEWS,
    TextView,
    declared_view,
    marked_view,
)
from sandbox_mcp.export_checks.limits import _SCAN_OVERLAP_BYTES
from sandbox_mcp.export_checks.text_scanner import _IncrementalTextScanner

_UTF8_VIEW = TextView("utf-8")


class StreamScanner:
    """Searches bytes that arrive in chunks, once as they are and once for each encoding that they may be in.

    `reads_start` is for a file on its own, whose first bytes can tell its encoding.
    """

    def __init__(self, *, extra_regex: str = "", reads_start: bool) -> None:
        self._extra_regex = extra_regex
        self._reads_start = reads_start
        self._previous_end = b""
        self._views: list[TextView] = []
        self._scanners: list[_IncrementalTextScanner] = []
        self._has_mark = False

    def feed(self, chunk: bytes) -> str | None:
        blocked = _scan_export(self._previous_end + chunk, extra_regex=self._extra_regex)
        if blocked:
            return blocked
        if self._reads_start:
            self._reads_start = False
            self._read_start(chunk)
        blocked = self._add_likely_views(chunk)
        self._previous_end = chunk[-_SCAN_OVERLAP_BYTES:]
        if blocked:
            return blocked
        for scanner in self._scanners:
            blocked = scanner.feed(chunk)
            if blocked:
                return blocked
        return None

    def finish(self) -> str | None:
        for scanner in self._scanners:
            blocked = scanner.finish()
            if blocked:
                return blocked
        return None

    def _read_start(self, chunk: bytes) -> None:
        marked = marked_view(chunk)
        self._has_mark = marked is not None
        view = marked or declared_view(chunk)
        if view:
            self._add(view)

    def _add_likely_views(self, chunk: bytes) -> str | None:
        """Start to read the text in the encodings that this chunk makes likely, from the end of the chunk before."""
        added = []
        if _UTF8_VIEW not in self._views and not self._has_mark and (b"&" in chunk or b"<" in chunk):
            added.append(self._add(_UTF8_VIEW))
        is_utf32 = any(view.encoding.startswith("utf-32") for view in self._views)
        if b"\x00" in chunk and not is_utf32 and UTF16_VIEWS[0] not in self._views:
            added.extend(self._add(view) for view in UTF16_VIEWS)
        for scanner in added:
            blocked = scanner.feed(self._previous_end)
            if blocked:
                return blocked
        return None

    def _add(self, view: TextView) -> _IncrementalTextScanner:
        scanner = _IncrementalTextScanner(view.encoding, extra_regex=self._extra_regex, byte_offset=view.skip)
        self._views.append(view)
        self._scanners.append(scanner)
        return scanner
