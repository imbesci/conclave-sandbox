from __future__ import annotations

import io
import zipfile
from typing import Literal

from sandbox_mcp.office.audit.nested_archives import is_tar_header_bytes
from sandbox_mcp.office.zip_files.end_record import has_aligned_zip_eocd


def _is_zip_bytes(data: bytes) -> bool:
    """Detect ZIP/OOXML archives even with prepended garbage bytes (SFX/prefix bypass, N3) or NUL padding that pushes
    the EOCD past the 65,557 bytes `zipfile.is_zipfile` searches (L-3)."""
    if len(data) < 22:
        return False
    return data[:4] == b"PK\x03\x04" or zipfile.is_zipfile(io.BytesIO(data)) or has_aligned_zip_eocd(data)


def _compressed_kind(data: bytes) -> Literal["gzip", "bz2", "xz"] | None:
    if data[:2] == b"\x1f\x8b":
        return "gzip"
    if data[:3] == b"BZh":
        return "bz2"
    if data[:6] == b"\xfd7zXZ\x00":
        return "xz"
    return None


def _is_tar_bytes(data: bytes) -> bool:
    """L-1: Match Python's `tarfile` header parser identically (ustar, v7, `0o...`, `+...`, base-256, NUL-padded)."""
    return is_tar_header_bytes(data)


def _is_compressed_or_tar_bytes(data: bytes) -> bool:
    return _compressed_kind(data) is not None or _is_tar_bytes(data)
