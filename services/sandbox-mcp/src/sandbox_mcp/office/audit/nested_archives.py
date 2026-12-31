from __future__ import annotations

import tarfile
import threading

from sandbox_mcp.office.audit.streams import _BoundedZipStream
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer

_NESTED_OOXML_EXTS = frozenset(
    {
        ".xlsx",
        ".xlsm",
        ".xltx",
        ".xltm",
        ".xlsb",
        ".xls",
        ".ods",
        ".odt",
        ".odp",
        ".odg",
        ".fods",
        ".fodt",
        ".fodp",
        ".fodg",
        ".docx",
        ".docm",
        ".pptx",
        ".pptm",
    }
)


_NESTED_ARCHIVE_EXTS = frozenset({".zip", ".tar", ".tgz", ".gz", ".bz2", ".xz"})


def is_tar_header_bytes(head: bytes) -> bool:
    """L-1: Match Python's `tarfile` header parser identically (ustar, v7, `0o...`, `+...`, base-256, NUL-padded)."""
    if len(head) < 512:
        return False
    hdr = head[:512]
    if not any(hdr):
        return False
    if hdr[257:262] == b"ustar":
        return True
    try:
        tarfile.TarInfo.frombuf(hdr, encoding="utf-8", errors="surrogateescape")
        return True
    except (tarfile.HeaderError, ValueError, OSError):
        return False


def _looks_like_nested_archive(head: bytes, tail: bytes) -> bool:
    if head[:4] == b"PK\x03\x04":
        return True
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return True
    if head[:2] == b"\x1f\x8b" or head[:3] == b"BZh" or head[:6] == b"\xfd7zXZ\x00":
        return True
    if is_tar_header_bytes(head):
        return True
    return b"PK\x05\x06" in tail


def _may_hold_nested_zip(
    max_entry_bytes: int,
    deadline: float | None,
    cancel_event: threading.Event | None,
    is_known_nested,
    head,
    mf_chk,
):
    bs2 = _BoundedZipStream(
        mf_chk,
        max_entry_bytes=max_entry_bytes,
        deadline=deadline,
        cancel_event=cancel_event,
    )
    zip_tail = ZipTailBuffer()
    while True:
        chunk = bs2.read(262_144)
        if not chunk:
            break
        zip_tail.push(chunk)
    may_be_nested = is_known_nested or zip_tail.has_eocd() or _looks_like_nested_archive(head, head)
    return may_be_nested
