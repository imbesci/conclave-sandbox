from __future__ import annotations

import threading
import time
from typing import Any

from lxml import etree as LET

_DISALLOWED_EXCEL_AUTO_PREFIXES = (
    "_xlnm.auto_open",
    "_xlnm.auto_close",
    "_xlnm.auto_activate",
    "_xlnm.auto_deactivate",
    "auto_open",
    "auto_close",
    "auto_activate",
    "auto_deactivate",
)


def _is_spreadsheet_ns(uri: str) -> bool:
    u = uri.lower()
    return "spreadsheetml" in u or "office/excel" in u


def _looks_like_xml_bytes(raw: bytes) -> bool:
    if not raw:
        return False
    if raw.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff", b"\x00<", b"<\x00")):
        return True
    return raw.lstrip()[:1] == b"<"


def _clear_stream_element(el: LET._Element) -> None:
    """Release an `lxml.iterparse` element and all preceding siblings so peak memory stays O(1)."""
    el.clear()
    parent = el.getparent()
    if parent is not None:
        while el.getprevious() is not None:
            del parent[0]


def _check_audit_abort(deadline: float | None, cancel_event: threading.Event | None) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise TimeoutError("export audit cancelled")
    if deadline is not None and time.monotonic() >= deadline:
        raise TimeoutError("export audit timed out")


class _BoundedZipStream:
    """Binary stream wrapper enforcing actual decompressed entry + cumulative archive limits while streaming."""

    def __init__(
        self,
        raw_stream: Any,
        *,
        max_entry_bytes: int,
        budget: list[int] | None = None,
        prefix: bytes = b"",
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
    ) -> None:
        self._raw = raw_stream
        self._max_entry = max_entry_bytes
        self._budget = budget
        self._prefix = prefix
        self._prefix_pos = 0
        self.bytes_read = len(prefix)
        self._deadline = deadline
        self._cancel = cancel_event

    def read(self, size: int = -1) -> bytes:
        _check_audit_abort(self._deadline, self._cancel)
        if self._prefix_pos < len(self._prefix):
            if size is None or size < 0:
                head = self._prefix[self._prefix_pos :]
                self._prefix_pos = len(self._prefix)
                rest = self._read_raw(-1)
                return head + rest
            end = min(len(self._prefix), self._prefix_pos + size)
            chunk = self._prefix[self._prefix_pos : end]
            self._prefix_pos = end
            if len(chunk) < size:
                chunk += self._read_raw(size - len(chunk))
            return chunk
        return self._read_raw(size)

    def _read_raw(self, size: int) -> bytes:
        _check_audit_abort(self._deadline, self._cancel)
        if size is None or size < 0:
            chunks: list[bytes] = []
            while True:
                c = self._read_raw(262_144)
                if not c:
                    break
                chunks.append(c)
            return b"".join(chunks)
        if size == 0:
            return b""
        room = self._max_entry - self.bytes_read
        if self._budget is not None:
            room = min(room, self._budget[0])
        to_read = min(size, max(0, room) + 1)
        data = self._raw.read(to_read)
        if not data:
            return b""
        self.bytes_read += len(data)
        if self.bytes_read > self._max_entry:
            raise ValueError("Office archive entry exceeds size limit")
        if self._budget is not None:
            self._budget[0] -= len(data)
            if self._budget[0] < 0:
                raise ValueError("Office archive exceeds total decompressed size limit")
        return data
