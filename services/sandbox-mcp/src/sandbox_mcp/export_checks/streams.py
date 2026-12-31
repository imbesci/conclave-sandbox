from __future__ import annotations

import threading
from typing import Any

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.limits import _MAX_TAR_META_GAP
from sandbox_mcp.export_checks.refusing import ExportRefused
from sandbox_mcp.export_checks.stream_scanner import StreamScanner
from sandbox_mcp.export_checks.tar_guard import TarGuard


class _PrefixStream:
    """Prepend an already-peeked byte prefix back onto a non-seekable stream while tracking byte offset and
    a 128 KB rolling tail. A `guard` and a `scanner` see each byte before the reader does."""

    def __init__(
        self,
        prefix: bytes,
        inner: Any,
        *,
        keep_tail: int = _MAX_TAR_META_GAP,
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
        guard: TarGuard | None = None,
        scanner: StreamScanner | None = None,
    ) -> None:
        self._prefix = prefix
        self._inner = inner
        self._keep_tail = keep_tail
        self._deadline = deadline
        self._cancel = cancel_event
        self._guard = guard
        self._scanner = scanner
        self._tail = bytearray()
        self.total_read = 0

    def read(self, size: int = -1) -> bytes:
        _check_server_abort(self._deadline, self._cancel)
        if not self._prefix:
            data = self._inner.read(size)
        elif size is None or size < 0:
            data = self._prefix + self._inner.read(-1)
            self._prefix = b""
        else:
            data = self._prefix[:size]
            self._prefix = self._prefix[size:]
            if len(data) < size:
                data += self._inner.read(size - len(data))
        if data:
            self._check(data)
            self._remember(data)
        return data

    def _check(self, data: bytes) -> None:
        if self._guard:
            self._guard.check(data)
        blocked = self._scanner.feed(data) if self._scanner else None
        if blocked:
            raise ExportRefused(blocked)

    def _remember(self, data: bytes) -> None:
        self.total_read += len(data)
        self._tail += data[-self._keep_tail :] if self._keep_tail else b""
        del self._tail[: max(0, len(self._tail) - self._keep_tail)]

    def tail_from(self, offset: int) -> bytes:
        """Return any bytes already delivered past `offset` (e.g. buffered inside `tarfile._Stream`)."""
        if offset >= self.total_read:
            return b""
        tail_start = self.total_read - len(self._tail)
        return bytes(self._tail[max(0, offset - tail_start) :])

    def slice_range(self, start: int, end: int) -> bytes | None:
        """Return exact bytes `[start:end]` from the rolling tail, or `None` if the span exceeded `keep_tail`."""
        if end <= start:
            return b""
        tail_start = self.total_read - len(self._tail)
        if start < tail_start:
            return None
        return bytes(self._tail[start - tail_start : min(end, self.total_read) - tail_start])
