from __future__ import annotations

import io
import posixpath
import zipfile
import zlib

from sandbox_mcp.office.limits import (
    MAX_ARCHIVE_ENTRIES,
    MAX_ARCHIVE_ENTRY_BYTES,
    MAX_ARCHIVE_RATIO,
    MAX_ARCHIVE_TOTAL_BYTES,
    MAX_OFFICE_INPUT_BYTES,
)
from sandbox_mcp.office.xml_names import _FIXED_ZIP_TIME
from sandbox_mcp.office.zip_files.checking import (
    iter_verified_zip_chunks,
    validate_zip_pre_open,
    validate_zip_strict_layout,
)


def _zip_write(zf: zipfile.ZipFile, name: str, data: str | bytes) -> None:
    info = zipfile.ZipInfo(name, date_time=_FIXED_ZIP_TIME)
    info.compress_type = zipfile.ZIP_DEFLATED
    zf.writestr(info, data.encode() if isinstance(data, str) else data)


def _read_zip_parts_with_meta(
    data: bytes,
    *,
    max_input_bytes: int = MAX_OFFICE_INPUT_BYTES,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
) -> tuple[dict[str, bytes], list[zipfile.ZipInfo], bytes]:
    """Validate archive bounds, strict ZIP layout, and stream-verify every entry via ``iter_verified_zip_chunks``
    in ONE single ZipFile open (catching forged ``file_size`` M-2, CRC mismatches, and trailing DEFLATE bytes).

    Returns ``(parts, infos, archive_comment)`` so callers can also audit entry/archive comments and extra fields.
    """
    if not data:
        raise ValueError("empty Office file")
    if len(data) > max_input_bytes:
        raise ValueError(f"Office file exceeds maximum input size ({max_input_bytes} bytes)")
    if data[:4] != b"PK\x03\x04":
        raise ValueError("corrupt or unreadable OOXML archive")
    eocd = validate_zip_pre_open(data, max_entries=max_entries)
    parts: dict[str, bytes] = {}
    infos: list[zipfile.ZipInfo] = []
    archive_comment = b""
    seen_names: set[str] = set()
    declared_total = 0
    total = 0
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            archive_comment = zf.comment
            infos = zf.infolist()
            if len(infos) > max_entries:
                raise ValueError("Office archive exceeds maximum entry count")
            validate_zip_strict_layout(data, infos, eocd=eocd)
            for info in infos:
                if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                    raise ValueError(f"unsupported ZIP compression method: {info.compress_type}")
                norm = posixpath.normpath(info.filename)
                if info.filename.startswith("/") or norm == ".." or norm.startswith("../"):
                    raise ValueError("Office archive contains unsafe path")
                if info.file_size > max_entry_bytes:
                    raise ValueError("Office archive entry exceeds size limit")
                if (
                    info.file_size > 1_000_000
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > max_ratio
                ):
                    raise ValueError("Office archive exceeds compression ratio limit")
                declared_total += info.file_size
                if declared_total > max_total_bytes:
                    raise ValueError("Office archive exceeds total decompressed size limit")
                key_low = info.filename.lower()
                if key_low in seen_names:
                    raise ValueError(f"Office archive contains duplicate entry: {info.filename}")
                seen_names.add(key_low)
                raw = b"".join(
                    iter_verified_zip_chunks(
                        data,
                        info,
                        max_entry_bytes=max_entry_bytes,
                        max_total_remaining=max_total_bytes - total,
                    )
                )
                if len(raw) > max_entry_bytes:
                    raise ValueError("Office archive entry exceeds size limit")
                total += len(raw)
                if total > max_total_bytes:
                    raise ValueError("Office archive exceeds total decompressed size limit")
                parts[info.filename] = raw
    except (zipfile.BadZipFile, zlib.error, RuntimeError, NotImplementedError, OSError) as exc:
        raise ValueError("corrupt or unreadable OOXML archive") from exc
    return parts, infos, archive_comment


def _read_zip_parts(
    data: bytes,
    *,
    max_input_bytes: int = MAX_OFFICE_INPUT_BYTES,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
) -> dict[str, bytes]:
    """Validate archive bounds, strict ZIP layout, and decompress every entry in ONE single ZipFile open."""
    parts, _, _ = _read_zip_parts_with_meta(
        data,
        max_input_bytes=max_input_bytes,
        max_entries=max_entries,
        max_entry_bytes=max_entry_bytes,
        max_total_bytes=max_total_bytes,
        max_ratio=max_ratio,
    )
    return parts


def _write_zip_parts(parts: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts.keys()):
            _zip_write(zf, name, parts[name])
    return buf.getvalue()
