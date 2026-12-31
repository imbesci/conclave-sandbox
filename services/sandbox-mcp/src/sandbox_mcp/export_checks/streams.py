from __future__ import annotations

import tarfile
import threading
from typing import Any

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.limits import _EXPORT_MAX_ENTRY_BYTES, _MAX_TAR_META_GAP, _SCAN_OVERLAP_BYTES
from sandbox_mcp.export_checks.tar_headers import _parse_pax_records, _TarDlpAbort, _TarHeaderGuardAbort
from sandbox_mcp.export_checks.text_scanner import _IncrementalTextScanner


class _PrefixStream:
    """Prepend an already-peeked byte prefix back onto a non-seekable stream while tracking byte offset,
    a 128 KB rolling tail, optional streaming DLP, AND an optional O(1)-RAM raw 512-byte tar header guard
    that blocks 4.5M-record PAX bombs and PAX-sparse members BEFORE `tarfile` allocates anything (H-1, H-4)."""

    def __init__(
        self,
        prefix: bytes,
        inner: Any,
        *,
        keep_tail: int = _MAX_TAR_META_GAP,
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
        dlp_extra_regex: str | None = None,
        tar_guard_max_entries: int | None = None,
        tar_guard_max_entry_bytes: int = _EXPORT_MAX_ENTRY_BYTES,
        tar_guard_strict_polyglot: bool = True,
    ) -> None:
        self._prefix = prefix
        self._pos = 0
        self._inner = inner
        self.total_read = 0
        self._keep_tail = keep_tail
        self._tail = bytearray()
        self._deadline = deadline
        self._cancel = cancel_event
        self._dlp_enabled = dlp_extra_regex is not None
        self._dlp_extra = dlp_extra_regex or ""
        self._dlp_raw_carry = b""
        self._dlp_scanners: list[_IncrementalTextScanner] = []
        self._dlp_utf8_added = False
        self._dlp_nul_added = False
        self.dlp_blocked: str | None = None
        self._tg_enabled = tar_guard_max_entries is not None
        self._tg_max_hdrs = (tar_guard_max_entries or 0) * 3
        self._tg_max_entry = tar_guard_max_entry_bytes
        self._tg_strict = tar_guard_strict_polyglot
        self._tg_offset = 0
        self._tg_next_hdr = 0
        self._tg_hdr_count = 0
        self._tg_hdr_buf = bytearray()
        self._tg_pax_rem = 0
        self._tg_pax_buf = bytearray()
        self._tg_pax_is_xhd = False
        self._tg_pending_pax_size: int | None = None
        self._tg_eof_zero = False

    def _guard_tar_chunk(self, data: bytes) -> None:
        if not self._tg_enabled or not data:
            return
        pos = 0
        n = len(data)
        while pos < n:
            if self._tg_eof_zero:
                if self._tg_strict and data[pos:].lstrip(b"\x00"):
                    raise _TarHeaderGuardAbort("trailing data after tar archive")
                self._tg_offset += n - pos
                return
            if self._tg_pax_rem > 0:
                take = min(n - pos, self._tg_pax_rem)
                self._tg_pax_buf.extend(data[pos : pos + take])
                pos += take
                self._tg_offset += take
                self._tg_pax_rem -= take
                if self._tg_pax_rem == 0:
                    payload = bytes(self._tg_pax_buf)
                    self._tg_pax_buf.clear()
                    err, ov = _parse_pax_records(
                        payload,
                        is_global=(not self._tg_pax_is_xhd),
                        max_entry_bytes=self._tg_max_entry,
                    )
                    if err:
                        raise _TarHeaderGuardAbort(err)
                    if ov is not None and self._tg_pax_is_xhd:
                        if self._tg_pending_pax_size is not None:
                            raise _TarHeaderGuardAbort("archive contains duplicate PAX size override")
                        self._tg_pending_pax_size = ov
                continue
            if self._tg_offset < self._tg_next_hdr:
                skip = min(n - pos, self._tg_next_hdr - self._tg_offset)
                pos += skip
                self._tg_offset += skip
                continue
            need = 512 - len(self._tg_hdr_buf)
            take = min(n - pos, need)
            self._tg_hdr_buf.extend(data[pos : pos + take])
            pos += take
            self._tg_offset += take
            if len(self._tg_hdr_buf) == 512:
                hdr = bytes(self._tg_hdr_buf)
                self._tg_hdr_buf.clear()
                if not any(hdr):
                    self._tg_eof_zero = True
                    continue
                self._tg_hdr_count += 1
                if self._tg_hdr_count > self._tg_max_hdrs:
                    raise _TarHeaderGuardAbort("archive contains too many entries")
                try:
                    ti = tarfile.TarInfo.frombuf(hdr, encoding="utf-8", errors="surrogateescape")
                except (tarfile.HeaderError, ValueError, OSError) as exc:
                    raise _TarHeaderGuardAbort("unreadable tar archive") from exc
                size = ti.size
                if ti.type in (
                    tarfile.XHDTYPE,
                    tarfile.XGLTYPE,
                    tarfile.GNUTYPE_LONGNAME,
                    tarfile.GNUTYPE_LONGLINK,
                ):
                    if size < 0 or size > 65_536:
                        raise _TarHeaderGuardAbort("archive contains oversized tar metadata header")
                    if ti.type in (tarfile.XHDTYPE, tarfile.XGLTYPE):
                        self._tg_pax_rem = size
                        self._tg_pax_is_xhd = ti.type == tarfile.XHDTYPE
                        self._tg_pax_buf.clear()
                elif ti.type in (tarfile.REGTYPE, tarfile.AREGTYPE, tarfile.DIRTYPE):
                    eff_size = self._tg_pending_pax_size if self._tg_pending_pax_size is not None else size
                    self._tg_pending_pax_size = None
                    if ti.type == tarfile.DIRTYPE and eff_size != 0:
                        raise _TarHeaderGuardAbort("archive contains non-empty directory member")
                    if eff_size < 0 or eff_size > self._tg_max_entry:
                        raise _TarHeaderGuardAbort("archive exceeds decompressed size limit")
                    size = eff_size
                elif ti.type in (tarfile.SYMTYPE, tarfile.LNKTYPE):
                    raise _TarHeaderGuardAbort("archive contains unsupported link member")
                else:
                    raise _TarHeaderGuardAbort("archive contains unsupported tar member type")
                self._tg_next_hdr = self._tg_offset + ((size + 511) // 512) * 512

    def _scan_dlp_chunk(self, data: bytes) -> None:
        if not self._dlp_enabled or not data:
            return
        blocked = _scan_export(self._dlp_raw_carry + data, extra_regex=self._dlp_extra)
        if blocked:
            self.dlp_blocked = blocked
            raise _TarDlpAbort(blocked)
        prev_carry = self._dlp_raw_carry
        self._dlp_raw_carry = data[-_SCAN_OVERLAP_BYTES:]
        new_sc: list[_IncrementalTextScanner] = []
        if not self._dlp_utf8_added and (b"&" in data or b"<" in data):
            self._dlp_utf8_added = True
            new_sc.append(_IncrementalTextScanner("utf-8", extra_regex=self._dlp_extra))
        if not self._dlp_nul_added and b"\x00" in data:
            self._dlp_nul_added = True
            for off in (0, 1):
                for enc in ("utf-16-le", "utf-16-be"):
                    new_sc.append(_IncrementalTextScanner(enc, extra_regex=self._dlp_extra, byte_offset=off))
        for nsc in new_sc:
            if prev_carry:
                b2 = nsc.feed(prev_carry)
                if b2:
                    self.dlp_blocked = b2
                    raise _TarDlpAbort(b2)
            self._dlp_scanners.append(nsc)
        for sc in self._dlp_scanners:
            b3 = sc.feed(data)
            if b3:
                self.dlp_blocked = b3
                raise _TarDlpAbort(b3)

    def _record(self, data: bytes) -> bytes:
        if data:
            self._guard_tar_chunk(data)
            self._scan_dlp_chunk(data)
            self.total_read += len(data)
            if self._keep_tail > 0:
                if len(data) >= self._keep_tail:
                    self._tail = bytearray(data[-self._keep_tail :])
                else:
                    self._tail.extend(data)
                    if len(self._tail) > self._keep_tail:
                        del self._tail[: len(self._tail) - self._keep_tail]
        return data

    def tail_from(self, offset: int) -> bytes:
        """Return any bytes already delivered past `offset` (e.g. buffered inside `tarfile._Stream`)."""
        if offset >= self.total_read:
            return b""
        tail_start = self.total_read - len(self._tail)
        if offset < tail_start:
            return bytes(self._tail)
        return bytes(self._tail[offset - tail_start :])

    def slice_range(self, start: int, end: int) -> bytes | None:
        """Return exact bytes `[start:end]` from the rolling tail, or `None` if the span exceeded `keep_tail`."""
        if end <= start:
            return b""
        end = min(end, self.total_read)
        tail_start = self.total_read - len(self._tail)
        if start < tail_start:
            return None
        return bytes(self._tail[start - tail_start : end - tail_start])

    def read(self, size: int = -1) -> bytes:
        _check_server_abort(self._deadline, self._cancel)
        if self._pos < len(self._prefix):
            if size is None or size < 0:
                head = self._prefix[self._pos :]
                self._pos = len(self._prefix)
                return self._record(head + self._inner.read(-1))
            end = min(len(self._prefix), self._pos + size)
            chunk = self._prefix[self._pos : end]
            self._pos = end
            if len(chunk) < size:
                chunk += self._inner.read(size - len(chunk))
            return self._record(chunk)
        return self._record(self._inner.read(size))
