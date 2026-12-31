from __future__ import annotations

import tarfile
import threading

from sandbox_mcp.export_checks.cancelling import _check_server_abort


class _TarDlpAbort(Exception):
    """Internal sentinel raised by `_PrefixStream` when streaming DLP catches a credential in tar bytes."""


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
    n = len(raw)
    pos = 0
    hdr_count = 0
    max_hdrs = max_entries * 3
    pending_pax_size: int | None = None
    while pos + 512 <= n:
        _check_server_abort(deadline, cancel_event)
        hdr = raw[pos : pos + 512]
        if not any(hdr):
            if strict_polyglot and raw[pos:].lstrip(b"\x00"):
                return "trailing data after tar archive"
            return None
        hdr_count += 1
        if hdr_count > max_hdrs:
            return "archive contains too many entries"
        try:
            ti = tarfile.TarInfo.frombuf(hdr, encoding="utf-8", errors="surrogateescape")
        except (tarfile.HeaderError, ValueError, OSError):
            return "unreadable tar archive"
        size = ti.size
        if ti.type in (tarfile.XHDTYPE, tarfile.XGLTYPE, tarfile.GNUTYPE_LONGNAME, tarfile.GNUTYPE_LONGLINK):
            if size < 0 or size > 65_536:
                return "archive contains oversized tar metadata header"
            if pos + 512 + size > n:
                return "unreadable tar archive"
            payload = raw[pos + 512 : pos + 512 + size]
            if ti.type in (tarfile.XHDTYPE, tarfile.XGLTYPE):
                err, ov = _parse_pax_records(
                    payload, is_global=(ti.type == tarfile.XGLTYPE), max_entry_bytes=max_entry_bytes
                )
                if err:
                    return err
                if ov is not None and ti.type == tarfile.XHDTYPE:
                    if pending_pax_size is not None:
                        return "archive contains duplicate PAX size override"
                    pending_pax_size = ov
        elif ti.type in (tarfile.REGTYPE, tarfile.AREGTYPE, tarfile.DIRTYPE):
            eff_size = pending_pax_size if pending_pax_size is not None else size
            pending_pax_size = None
            if ti.type == tarfile.DIRTYPE and eff_size != 0:
                return "archive contains non-empty directory member"
            if eff_size < 0 or eff_size > max_entry_bytes:
                return "archive exceeds decompressed size limit"
            size = eff_size
        elif ti.type in (tarfile.SYMTYPE, tarfile.LNKTYPE):
            return "archive contains unsupported link member"
        else:
            return "archive contains unsupported tar member type"
        pos += 512 + ((size + 511) // 512) * 512
    return None
