from __future__ import annotations

import threading
from typing import Any

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.limits import _SCAN_CHUNK_BYTES
from sandbox_mcp.export_checks.stream_scanner import StreamScanner
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer


def _scan_stream_normalized(
    stream: Any,
    *,
    cap: int,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> tuple[str | None, int, bool]:
    """Single-pass O(1)-RAM DLP scan of a binary stream (e.g. 58 MB `.csv.gz` or tar CSV member, M-3, L-3, L-4).

    Returns `(blocked_msg, bytes_read, saw_zip_eocd)` without materializing the stream in RAM.
    """
    read_total = 0
    tail = ZipTailBuffer()
    scanner = StreamScanner(extra_regex=extra_regex, reads_start=True)
    while True:
        _check_server_abort(deadline, cancel_event)
        room = max(0, cap - read_total)
        chunk = stream.read(min(_SCAN_CHUNK_BYTES, room + 1))
        if not chunk:
            break
        read_total += len(chunk)
        if read_total > cap:
            return "export refused: deliverable exceeds decompressed size limit", read_total, False
        blocked = scanner.feed(chunk)
        if blocked:
            return blocked, read_total, False
        tail.push(chunk)
    blocked = scanner.finish()
    return blocked, read_total, blocked is None and tail.has_eocd()
