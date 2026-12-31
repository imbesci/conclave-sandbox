from __future__ import annotations

import threading
from functools import partial

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.decoded_views import chunks_from, likely_views, scan_views


def _scan_export_normalized(
    data: bytes,
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Streaming, memory-bounded O(N) DLP scanner honoring deadline/cancel across raw bytes, declared/UTF-8/UTF-16/UTF-32
    encodings, XML numeric/named entities, and arbitrary-length XML tag stripping (H-2, H4, N3, N7)."""
    if not data:
        return None
    _check_server_abort(deadline, cancel_event)
    blocked = _scan_export(data, extra_regex=extra_regex)
    if blocked:
        return blocked
    views = likely_views(
        data[:512],
        has_markup=b"&" in data or b"<" in data,
        has_zeros=b"\x00" in data,
        has_double_zeros=b"\x00\x00" in data,
    )
    return scan_views(
        views,
        partial(chunks_from, data),
        extra_regex=extra_regex,
        deadline=deadline,
        cancel_event=cancel_event,
    )
