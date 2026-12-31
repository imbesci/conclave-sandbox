from __future__ import annotations

import tarfile
import threading

from sandbox_mcp.export_checks.cancelling import _check_server_abort

BLOCK = 512
PAX_TYPES = (tarfile.XHDTYPE, tarfile.XGLTYPE)
_METADATA_TYPES = (*PAX_TYPES, tarfile.GNUTYPE_LONGNAME, tarfile.GNUTYPE_LONGLINK)
_MEMBER_TYPES = (tarfile.REGTYPE, tarfile.AREGTYPE, tarfile.DIRTYPE)
_MAX_METADATA_BYTES = 65_536


class _TarHeaderGuardAbort(Exception):
    """H-1 / H-4: Raised before `tarfile` consumes an oversized PAX header, sparse member, or bad member type."""


def _parse_pax_records(
    payload: bytes, *, is_global: bool, max_entry_bytes: int
) -> tuple[str | None, int | None]:
    """H-3 + M-2 + M-4: Strictly parse PAX extended header records by declared record length (NEVER regexing inside
    `comment=` values!). Rejects malformed records, sparse keys, global `size`, duplicate `size`, and non-decimal `size`."""
    pos = 0
    n = len(payload)
    seen_size: int | None = None
    while pos < n:
        sp = payload.find(b" ", pos)
        if sp <= pos:
            return "unreadable PAX tar metadata", None
        len_bytes = payload[pos:sp]
        if len(len_bytes) > 12 or not len_bytes.isdigit():
            return "unreadable PAX tar metadata", None
        rec_len = int(len_bytes)
        if rec_len < 5 or pos + rec_len > n:
            return "unreadable PAX tar metadata", None
        rec = payload[pos : pos + rec_len]
        if not rec.endswith(b"\n"):
            return "unreadable PAX tar metadata", None
        body = rec[sp - pos + 1 : -1]
        eq = body.find(b"=")
        if eq <= 0:
            return "unreadable PAX tar metadata", None
        key = body[:eq].decode("utf-8", errors="replace")
        val = body[eq + 1 :]
        klow = key.lower()
        if klow.startswith("gnu.sparse"):
            return "archive contains unsupported sparse tar member", None
        if key == "size":
            if is_global:
                return "archive contains disallowed global PAX size override", None
            if seen_size is not None:
                return "archive contains duplicate PAX size override", None
            if len(val) > 20 or not val.isdigit():
                return "archive contains invalid PAX size override", None
            ov = int(val)
            if ov > max_entry_bytes:
                return "archive exceeds decompressed size limit", None
            seen_size = ov
        pos += rec_len
    return None, seen_size


class TarHeaderRules:
    """What the 512-byte headers of a tar may say. Used before `tarfile` sees them, so that it cannot be made to
    use a lot of memory (H-1, H-4)."""

    def __init__(self, *, max_entries: int, max_entry_bytes: int) -> None:
        self._headers_left = max_entries * 3
        self._max_entry_bytes = max_entry_bytes
        self._size_from_pax: int | None = None

    def read_header(self, header: bytes) -> tuple[bytes, int]:
        """The type of the member and the size of the data that follows its header."""
        self._headers_left -= 1
        if self._headers_left < 0:
            raise _TarHeaderGuardAbort("archive contains too many entries")
        try:
            member = tarfile.TarInfo.frombuf(header, encoding="utf-8", errors="surrogateescape")
        except (tarfile.HeaderError, ValueError, OSError) as exc:
            raise _TarHeaderGuardAbort("unreadable tar archive") from exc
        if member.type in _METADATA_TYPES:
            if not 0 <= member.size <= _MAX_METADATA_BYTES:
                raise _TarHeaderGuardAbort("archive contains oversized tar metadata header")
            return member.type, member.size
        if member.type in _MEMBER_TYPES:
            return member.type, self._member_size(member)
        if member.type in (tarfile.SYMTYPE, tarfile.LNKTYPE):
            raise _TarHeaderGuardAbort("archive contains unsupported link member")
        raise _TarHeaderGuardAbort("archive contains unsupported tar member type")

    def _member_size(self, member: tarfile.TarInfo) -> int:
        size = member.size if self._size_from_pax is None else self._size_from_pax
        self._size_from_pax = None
        if member.type == tarfile.DIRTYPE and size != 0:
            raise _TarHeaderGuardAbort("archive contains non-empty directory member")
        if not 0 <= size <= self._max_entry_bytes:
            raise _TarHeaderGuardAbort("archive exceeds decompressed size limit")
        return size

    def read_pax_records(self, member_type: bytes, records: bytes) -> None:
        error, size = _parse_pax_records(
            records, is_global=member_type == tarfile.XGLTYPE, max_entry_bytes=self._max_entry_bytes
        )
        if error:
            raise _TarHeaderGuardAbort(error)
        if size is not None and member_type == tarfile.XHDTYPE:
            if self._size_from_pax is not None:
                raise _TarHeaderGuardAbort("archive contains duplicate PAX size override")
            self._size_from_pax = size


def padded_size(size: int) -> int:
    """How much room `size` bytes take in a tar, which is made of blocks of 512 bytes."""
    return (size + BLOCK - 1) // BLOCK * BLOCK


def _check_tar_headers(
    raw: bytes,
    rules: TarHeaderRules,
    strict_polyglot: bool,
    deadline: float | None,
    cancel_event: threading.Event | None,
) -> None:
    at = 0
    while at + BLOCK <= len(raw):
        _check_server_abort(deadline, cancel_event)
        header = raw[at : at + BLOCK]
        if not any(header):
            if strict_polyglot and raw[at:].lstrip(b"\x00"):
                raise _TarHeaderGuardAbort("trailing data after tar archive")
            return
        member_type, size = rules.read_header(header)
        at += BLOCK
        if member_type in _METADATA_TYPES:
            if at + size > len(raw):
                raise _TarHeaderGuardAbort("unreadable tar archive")
            if member_type in PAX_TYPES:
                rules.read_pax_records(member_type, raw[at : at + size])
        at += padded_size(size)


def _precheck_tar_bytes(
    raw: bytes,
    *,
    max_entries: int,
    max_entry_bytes: int,
    strict_polyglot: bool = True,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """H-1 / H-3 / H-4 / M-2: O(headers) length-exact pre-scan of seekable tar bytes BEFORE `tarfile.open`."""
    rules = TarHeaderRules(max_entries=max_entries, max_entry_bytes=max_entry_bytes)
    try:
        _check_tar_headers(raw, rules, strict_polyglot, deadline, cancel_event)
    except _TarHeaderGuardAbort as exc:
        return str(exc)
    return None
