"""The ways to read bytes as text. A secret can be written in any of them, so each is searched."""

from __future__ import annotations

import codecs
import re
import threading
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.limits import _SCAN_CHUNK_BYTES
from sandbox_mcp.export_checks.text_scanner import _IncrementalTextScanner, bytes_per_unit

_DECLARED_ENCODING_RE = re.compile(rb'encoding\s*=\s*["\']([A-Za-z0-9._-]+)["\']', re.IGNORECASE)
_BYTE_ORDER_MARKS = {
    b"\xff\xfe\x00\x00": "utf-32-le",
    b"\x00\x00\xfe\xff": "utf-32-be",
    b"\xff\xfe": "utf-16-le",
    b"\xfe\xff": "utf-16-be",
}
_UNSAFE_XML_CODECS = frozenset(
    {
        "undefined",
        "idna",
        "punycode",
        "unicode_escape",
        "unicode-escape",
        "raw_unicode_escape",
        "raw-unicode-escape",
        "hex",
        "hex_codec",
        "base64",
        "base64_codec",
        "bz2",
        "bz2_codec",
        "zlib",
        "zlib_codec",
        "uu",
        "uu_codec",
        "quopri",
        "quopri_codec",
        "rot_13",
        "rot13",
    }
)


@dataclass(frozen=True)
class TextView:
    """One way to read bytes as text: from which byte on, and in which encoding."""

    encoding: str
    skip: int = 0
    is_declared: bool = False


UTF16_VIEWS = tuple(TextView(encoding, skip) for skip in (0, 1) for encoding in ("utf-16-le", "utf-16-be"))
UTF32_VIEWS = tuple(TextView(encoding, skip) for skip in range(4) for encoding in ("utf-32-le", "utf-32-be"))


def _is_safe_text_encoding(enc_name: str) -> bool:
    """L-3: Validate an untrusted XML `encoding="..."` attribute before decoding so `undefined`, `idna`, `punycode`,
    and bytes-to-bytes codecs (`hex`) never raise `UnicodeError` or stall."""
    name = enc_name.strip().lower()
    if not name or name in _UNSAFE_XML_CODECS or name.replace("-", "_") in _UNSAFE_XML_CODECS:
        return False
    try:
        if not getattr(codecs.lookup(enc_name), "_is_text_encoding", True):
            return False
        b"a".decode(enc_name, errors="ignore")
    except (LookupError, UnicodeError, TypeError, ValueError):
        return False
    return True


def marked_view(start: bytes) -> TextView | None:
    """The encoding that a byte order mark at the start gives."""
    for mark, encoding in _BYTE_ORDER_MARKS.items():
        if start.startswith(mark):
            return TextView(encoding, len(mark))
    return None


def declared_view(start: bytes) -> TextView | None:
    """The encoding that an XML declaration at the start gives, unless it is the usual one."""
    match = _DECLARED_ENCODING_RE.search(start[:256])
    if not match:
        return None
    encoding = match.group(1).decode("ascii", errors="ignore")
    if encoding.lower() in ("utf-8", "utf8", "ascii") or not _is_safe_text_encoding(encoding):
        return None
    return TextView(encoding, is_declared=True)


def likely_views(
    start: bytes, *, has_markup: bool, has_zeros: bool, has_double_zeros: bool
) -> Iterator[TextView]:
    marked = marked_view(start)
    if marked:
        yield marked
        return
    declared = declared_view(start)
    if declared:
        yield declared
    if has_markup:
        yield TextView("utf-8")
    if has_zeros:
        yield from UTF16_VIEWS
    if has_double_zeros:
        yield from UTF32_VIEWS


def decoded_chunks(chunks: Iterable[bytes], encoding: str) -> Iterator[str]:
    unit = bytes_per_unit(encoding)
    leftover = b""
    for chunk in chunks:
        whole = leftover + chunk
        end = len(whole) - len(whole) % unit
        leftover = whole[end:]
        if end:
            yield whole[:end].decode(encoding, errors="ignore")


def scan_text_chunks(
    chunks: Iterable[str],
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Stream-scan non-overlapping decoded chunks across raw/entity, simple-tag, and quote/comment-aware views in O(N)."""
    scanner = _IncrementalTextScanner("utf-8", extra_regex=extra_regex)
    for chunk in chunks:
        _check_server_abort(deadline, cancel_event)
        blocked = scanner.feed_text(chunk)
        if blocked:
            return blocked
    return scanner.finish()


def scan_views(
    views: Iterable[TextView],
    read_from: Callable[[int], Iterable[bytes]],
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Search each view of the bytes that `read_from(skip)` gives."""
    for view in views:
        try:
            blocked = scan_text_chunks(
                decoded_chunks(read_from(view.skip), view.encoding),
                extra_regex=extra_regex,
                deadline=deadline,
                cancel_event=cancel_event,
            )
        except (LookupError, UnicodeError, TypeError, ValueError):
            if not view.is_declared:
                raise
            continue
        if blocked:
            return blocked
    return None


def chunks_from(data: bytes, start: int) -> Iterator[bytes]:
    for at in range(start, len(data), _SCAN_CHUNK_BYTES):
        yield data[at : at + _SCAN_CHUNK_BYTES]
