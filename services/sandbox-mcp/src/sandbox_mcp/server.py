"""Sandbox MCP server: one persistent Python session per conversation, with label tracking on everything that comes out.

One session per chat, room thread, background run, or subagent, backed by a clean sandbox on demand. The sandbox holds no
credentials and has no route to data: data goes in only as artifacts the data servers exported, which this server copies
in after checking they belong to the space and the epoch may read them.

Label rule: a session's label set is the union of every label that ever entered it, across every question and across
idle pause/restore cycles. Everything that comes out carries the whole set and is synced to core's read log for the
calling task tree before any output or artifact is returned.
"""

from __future__ import annotations

import asyncio
import base64
import bz2
import contextlib
import contextvars
import hashlib
import html
import io
import json
import logging
import lzma
import math
import mimetypes
import os
import posixpath
import re
import stat
import tarfile
import threading
import time
import uuid
import zipfile
import zlib
from collections.abc import Callable
from contextlib import asynccontextmanager
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, Literal
from urllib.parse import urlparse

import httpx
import uvicorn
from conclave_contracts import CONCLAVE_META_KEY, ToolResultMeta
from conclave_mcp_kit import (
    ArtifactStore,
    CoreClient,
    Guard,
    build_server,
    labeled_result,
    refused,
    text_result,
)
from conclave_mcp_kit.guard import Call
from conclave_mcp_kit.server import http_app as kit_http_app
from conclave_mcp_kit.stores import connect_sync
from mcp.types import CallToolResult, ImageContent, TextContent

from .backends import Backend, SandboxPathError, backend_from_env, safe_user_path

log = logging.getLogger("conclave.sandbox.server")
from .config import Limits
from .deliverables import (
    DeliverableProvenance,
    build_ic_memo_pdf,
)
from .office import (
    _ZIP_EOCD_SIG,
    _ZIP_TAIL_SCAN_BYTES,
    MAX_ARCHIVE_ENTRIES,
    MAX_ARCHIVE_ENTRY_BYTES,
    MAX_ARCHIVE_RATIO,
    MAX_ARCHIVE_TOTAL_BYTES,
    MAX_INSPECT_JSON_BYTES,
    MAX_OFFICE_INPUT_BYTES,
    ZipTailBuffer,
    audit_odf_flat_xml,
    audit_ooxml_zip_stream,
    has_aligned_zip_eocd,
    is_tar_header_bytes,
    iter_verified_zip_chunks,
    looks_like_flat_odf_bytes,
    stream_looks_like_flat_odf,
    validate_office_input_bounds,
    validate_zip_pre_open,
    validate_zip_strict_layout,
    verify_office_output_invariants,
)
from .office_worker import OfficeWorkerError, disable_process_dumpable, run_office_in_executor
from .pptx_templates import search_harvested_icons, validate_font_bytes
from .sessions import MAX_SEED_PATHS, SaveReport, SessionBusy, SessionLease, SessionManager
from .snapshots import SnapshotStore
from .store import SandboxStore

SERVER = "sandbox"
TEMPLATES = {"python"}
MAX_TIMEOUT = 900
# N3: Align aggregate auxiliary asset budget with the 10 MB Office package limit minus XML overhead headroom
MAX_PPTX_AUX_ASSETS_BYTES = max(1_000_000, MAX_OFFICE_INPUT_BYTES - 500_000)
MAX_PPTX_IMAGES = 20
MAX_PPTX_CUSTOM_FONTS = 4

_CREDENTIAL_PATTERNS = [
    re.compile(rb"(?:AKIA|ASIA)[0-9A-Z]{16}"),
    re.compile(rb"-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----"),
]
# Linear O(N) possessive-quantifier JWT matcher (avoids quadratic backtracking on 256 KB of repeated 'eyJ').
_JWT_CAND_RE = re.compile(
    rb"(?<![A-Za-z0-9_-])([A-Za-z0-9_-]++)(?=\.eyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{12,})"
)


def _looks_like_jwt_header(head: bytes) -> bool:
    if len(head) < 11 or len(head) > 4096:
        return False
    try:
        padded = head + b"=" * (-len(head) % 4)
        obj = json.loads(base64.urlsafe_b64decode(padded))
        return isinstance(obj, dict) and "alg" in obj
    except Exception:  # noqa: BLE001
        return False


def _has_jwt_bytes(data: bytes) -> bool:
    if b"eyJ" not in data:
        return False
    for m in _JWT_CAND_RE.finditer(data):
        seg = m[1][-4096:]
        pos = 0
        while True:
            idx = seg.find(b"eyJ", pos)
            if idx == -1 or len(seg) - idx < 11:
                break
            if _looks_like_jwt_header(seg[idx:]):
                return True
            pos = idx + 3
    return False


def _scan_export(data: bytes, *, extra_regex: str = "") -> str | None:
    """Block credential-like material (and env/platform configured deny regex) from leaving a sandbox."""
    for pat in _CREDENTIAL_PATTERNS:
        if pat.search(data):
            return "export refused: content looks like a credential"
    if _has_jwt_bytes(data):
        return "export refused: content looks like a credential"
    for extra in (os.environ.get("CONCLAVE_EXPORT_DENY_REGEX", "").strip(), extra_regex.strip()):
        if not extra:
            continue
        try:
            if re.search(extra.encode(), data, re.IGNORECASE):  # as every other place this pattern is checked
                return "export refused: content matched blocked export policy"
        except re.error:
            return "export refused: invalid platform export deny policy"
    return None


_XML_ENC_RE = re.compile(rb'encoding\s*=\s*["\']([A-Za-z0-9._-]+)["\']', re.IGNORECASE)
MAX_ZIP_SCAN_DEPTH = 4
_SCAN_CHUNK_BYTES = 262_144
_SCAN_OVERLAP_BYTES = 4_096
_EXPORT_MAX_ENTRIES = 10_000
_EXPORT_MAX_ENTRY_BYTES = 60_000_000
_EXPORT_MAX_TOTAL_BYTES = 120_000_000
_EXPORT_MAX_NESTED_BYTES = 20_000_000
_EXPORT_MAX_RATIO = 500
_EXPORT_AUDIT_TIMEOUT_SECONDS = 25.0
_MAX_TAR_META_GAP = 131_072
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_DISALLOWED_BINARY_EXCEL_EXTS = frozenset({".xlsb", ".xls", ".xlt", ".xla"})
_OOXML_EXPORT_EXTS = frozenset({
    ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb",
    ".ods", ".odt", ".odp", ".odg", ".fods", ".fodt", ".fodp", ".fodg",
    ".docx", ".docm", ".pptx", ".pptm", ".potx", ".potm",
})
_ARCHIVE_EXPORT_EXTS = frozenset({".zip", ".tar", ".tgz", ".gz", ".bz2", ".xz"})


def _check_server_abort(deadline: float | None, cancel_event: threading.Event | None) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise TimeoutError("export audit cancelled")
    if deadline is not None and time.monotonic() >= deadline:
        raise TimeoutError("export audit timed out")


# Bounds how many lxml worker threads parse at once, matching the default executor `asyncio.to_thread` would have used.
_FRESH_THREAD_SLOTS = threading.BoundedSemaphore(min(32, (os.cpu_count() or 1) + 4))


async def _run_in_fresh_thread[T](fn: Callable[..., T], /, *args: Any, **kwargs: Any) -> T:
    """H-1: Run `fn` in its own short-lived daemon thread instead of a pooled `asyncio.to_thread` worker.

    libxml2 interns every tag, attribute, PI target, and short whitespace run in a per-thread `xmlDict` that is only
    freed when the OS thread exits, so a pooled worker grows with every hostile file it ever parsed. Uses an
    `asyncio.Event` signalled via `loop.call_soon_threadsafe` (zero busy-polling) and releases the bounded concurrency
    slot before waking the event loop so the awaiting coroutine resumes immediately without blocking on OS thread join."""
    loop = asyncio.get_running_loop()
    done = asyncio.Event()
    ctx = contextvars.copy_context()
    outcome: list[Any] = [None, None]  # [result, error]

    def _worker() -> None:
        try:
            with _FRESH_THREAD_SLOTS:
                outcome[0] = ctx.run(fn, *args, **kwargs)
        except BaseException as exc:  # noqa: BLE001 - delivered to the awaiting coroutine
            outcome[1] = exc
        finally:
            # RuntimeError: the event loop closed while the worker ran, so nobody is waiting any more.
            with contextlib.suppress(RuntimeError):
                loop.call_soon_threadsafe(done.set)

    thread = threading.Thread(target=_worker, name="sandbox-audit", daemon=True)
    thread.start()
    await done.wait()
    result, error = outcome
    outcome[0] = outcome[1] = None
    if error is not None:
        if isinstance(error, StopIteration):  # A Future/coroutine refuses StopIteration.
            raise RuntimeError("worker raised StopIteration") from error
        raise error
    return result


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
        # L-3: Bound digit length BEFORE calling `int()` so 5,000-digit PAX lengths never raise ValueError!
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
        # H-1 / H-4: Raw 512-byte tar block guard state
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
                if ti.type in (tarfile.XHDTYPE, tarfile.XGLTYPE, tarfile.GNUTYPE_LONGNAME, tarfile.GNUTYPE_LONGLINK):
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


def _read_bounded_single_copy(
    head: bytes,
    stream: Any,
    *,
    cap: int,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> bytes | None:
    """M-3: Read `head` + `stream` into ONE bytearray (never allocating both `rest` and `head + rest`)."""
    if len(head) > cap:
        return None
    buf = bytearray(head)
    while True:
        _check_server_abort(deadline, cancel_event)
        rem = cap - len(buf)
        chunk = stream.read(min(262_144, rem + 1))
        if not chunk:
            break
        if len(buf) + len(chunk) > cap:
            return None
        buf.extend(chunk)
    return bytes(buf)


def _validate_tar_member_and_meta(
    member: tarfile.TarInfo,
    meta_bytes: bytes | None,
    *,
    prefix: str,
    dlp_extra_regex: str | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """H-1: Enforce strict tar member-type allowlist (regular files & directories ONLY, NO PAX-sparse members!),
    cap PAX/longname metadata, reject hidden ZIP payloads in tar metadata/padding, and run DLP on metadata."""
    if member.type in (tarfile.SYMTYPE, tarfile.LNKTYPE):
        return f"{prefix}: archive contains unsupported link member"
    if member.type not in (tarfile.REGTYPE, tarfile.AREGTYPE, tarfile.DIRTYPE):
        return f"{prefix}: archive contains unsupported tar member type"
    if member.sparse is not None or any(
        str(k).upper().startswith("GNU.SPARSE") for k in (member.pax_headers or ())
    ):
        return f"{prefix}: archive contains unsupported sparse tar member"
    if len(member.name) > 4_096 or "\x00" in member.name:
        return f"{prefix}: archive contains unsafe tar member name"
    pax_size = sum(len(str(k)) + len(str(v)) for k, v in (member.pax_headers or {}).items())
    if pax_size > 65_536:
        return f"{prefix}: archive contains oversized PAX metadata"
    if meta_bytes is None:
        return f"{prefix}: archive contains oversized tar metadata or padding"
    if b"PK\x05\x06" in meta_bytes or b"PK\x03\x04" in meta_bytes:
        return f"{prefix}: archive contains hidden ZIP payload in tar metadata"
    if dlp_extra_regex is not None:
        blocked = _scan_export_normalized(
            meta_bytes, extra_regex=dlp_extra_regex, deadline=deadline, cancel_event=cancel_event
        )
        if blocked:
            return blocked
        meta_txt = "\n".join(
            [
                member.name,
                member.uname or "",
                member.gname or "",
                member.linkname or "",
                *(f"{k}={v}" for k, v in (member.pax_headers or {}).items()),
            ]
        )
        blocked2 = _scan_export_normalized(
            meta_txt.encode("utf-8", errors="ignore"),
            extra_regex=dlp_extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if blocked2:
            return blocked2
    return None


class _BoundedDecompressStream:
    """Streaming gzip/bz2/xz decompressor enforcing `max_bytes`, `max_ratio`, concatenated streams, and
    rejecting (or exposing for DLP when `strict_polyglot=False`, L-4) trailing polyglot bytes (H-1, M-3)."""

    def __init__(
        self,
        data: bytes,
        kind: Literal["gzip", "bz2", "xz"],
        *,
        max_bytes: int,
        max_ratio: int,
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
        strict_polyglot: bool = True,
    ) -> None:
        self._data = data
        self._kind = kind
        self._max_bytes = max_bytes
        self._max_ratio = max_ratio
        self._deadline = deadline
        self._cancel = cancel_event
        self._strict_polyglot = strict_polyglot
        self._pos = 0
        self._pending = b""
        self._dec: Any = None
        self._out_buf = bytearray()
        self.total_out = 0
        self.eof = False
        self.trailing_offset: int | None = None
        self._open_next()

    def _new_dec(self) -> Any:
        if self._kind == "gzip":
            return zlib.decompressobj(16 + zlib.MAX_WBITS)
        if self._kind == "bz2":
            return bz2.BZ2Decompressor()
        return lzma.LZMADecompressor()

    def _next_input_bytes(self) -> bytes:
        if self._pending:
            out = self._pending
            self._pending = b""
            return out
        if self._pos >= len(self._data):
            return b""
        chunk = self._data[self._pos : self._pos + 65_536]
        self._pos += len(chunk)
        return chunk

    def _open_next(self) -> None:
        # Advance past NUL padding between concatenated streams; refuse non-zero trailing data when strict_polyglot!
        while True:
            if not self._pending:
                if self._pos >= len(self._data):
                    self.eof = True
                    self._dec = None
                    return
                self._pending = self._data[self._pos : self._pos + 65_536]
                self._pos += len(self._pending)
            stripped = self._pending.lstrip(b"\x00")
            if stripped:
                self._pending = stripped
                break
            self._pending = b""
        magic = _STREAM_MAGIC[self._kind]
        while len(self._pending) < len(magic) and self._pos < len(self._data):
            nxt = self._data[self._pos : self._pos + 65_536]
            self._pos += len(nxt)
            self._pending += nxt
        if not self._pending.startswith(magic):
            if self._strict_polyglot:
                raise ValueError("trailing data after compressed stream")
            # L-4: Non-strict mode (`snapshot`): stop decompressing and expose trailing slice for DLP scanning.
            self.trailing_offset = max(0, self._pos - len(self._pending))
            self.eof = True
            self._dec = None
            return
        self._dec = self._new_dec()

    def _pump(self, want: int) -> None:
        while not self.eof and len(self._out_buf) < want:
            _check_server_abort(self._deadline, self._cancel)
            if self._dec is None:
                self._open_next()
                if self.eof:
                    break
            room = self._max_bytes - self.total_out + 1
            step = min(max(want - len(self._out_buf), 65_536), room)
            try:
                if self._kind == "gzip":
                    if self._dec.unconsumed_tail:
                        produced = self._dec.decompress(self._dec.unconsumed_tail, step)
                    else:
                        inp = self._next_input_bytes()
                        if not inp:
                            if not self._dec.eof:
                                raise ValueError("truncated compressed stream")
                            produced = b""
                        else:
                            produced = self._dec.decompress(inp, step)
                elif self._kind == "bz2":
                    if self._dec.needs_input:
                        inp = self._next_input_bytes()
                        if not inp:
                            raise ValueError("truncated compressed stream")
                        produced = self._dec.decompress(inp, max_length=step)
                    else:
                        produced = self._dec.decompress(b"", max_length=step)
                else:
                    if self._dec.needs_input:
                        inp = self._next_input_bytes()
                        if not inp:
                            raise ValueError("truncated compressed stream")
                        produced = self._dec.decompress(inp, max_length=step)
                    else:
                        produced = self._dec.decompress(b"", max_length=step)
            except (zlib.error, OSError, EOFError, lzma.LZMAError) as exc:
                raise ValueError("corrupt compressed stream") from exc

            if produced:
                self.total_out += len(produced)
                if self.total_out > self._max_bytes:
                    raise ValueError("deliverable exceeds decompressed size limit")
                if self.total_out > 1_000_000 and len(self._data) > 0 and (self.total_out / len(self._data)) > self._max_ratio:
                    raise ValueError("deliverable archive exceeds compression ratio limit")
                self._out_buf.extend(produced)

            if self._dec.eof:
                unused = self._dec.unused_data
                self._pending = unused + self._pending
                self._dec = None
                self._open_next()

    def read(self, size: int = -1) -> bytes:
        if size is None or size < 0:
            chunks: list[bytes] = []
            while True:
                c = self.read(262_144)
                if not c:
                    break
                chunks.append(c)
            return b"".join(chunks)
        if size == 0:
            return b""
        if len(self._out_buf) < size and not self.eof:
            self._pump(size)
        out = bytes(self._out_buf[:size])
        del self._out_buf[: len(out)]
        return out


# H-2: Strictly O(N) C-level tag regexes: no atom after `<` can match `<`, so every `<` partitions the string into
# disjoint spans with zero backtracking on ANY input (`"<a"*262144`, `"<a\""*131072`, `"<!--"*131072`, 20 MB XML).
_FAST_SIMPLE_TAG_RE = re.compile(r"<[^<>]*>")
_FAST_QTAG_RE = re.compile(r"""<[A-Za-z/?!][^<>'"]*(?:(?:"[^"<]*"|'[^'<]*')[^<>'"]*)*>""")

# L-1: XML and HTML5 disagree about where markup ends, and an exported file may be read as either, so each grammar gets
# its own tokenizer. Both consume the ORIGINAL text exactly once, left to right: re-scanning stripped output would join
# unrelated characters into new "tags" (`<<b></b>a KEY >`). Each regex is `closed token | (?P<open>unclosed token)`;
# the second branch swallows everything to the end, so no `<` is ever retried and both stay O(N) on any input.
_XML_MARKUP_RE = re.compile(
    r"""
    <(?:
        !--(?:[^-]++|-(?!->))*+-->
      | \?(?:[^?]++|\?(?!>))*+\?>
      | (?!!--|\?)[A-Za-z_:/!\x80-\U0010ffff](?:[^"'>]++|"[^"]*+"|'[^']*+')*+>
    )
    | (?P<open><[A-Za-z_:/!?\x80-\U0010ffff].*+)
    """,
    re.VERBOSE | re.DOTALL,
)
_HWS = r"\t\n\f\r\x20"
# One attribute: a quote only opens a value right after `=` (`</b " >` and `<b a=x">` hold no quoted value). The final
# lookahead makes a value that is still open at the end of the text fail here instead of being misread as a name.
_HTML_ATTR = (
    rf"""[^{_HWS}/>][^{_HWS}/>=]*+"""
    rf"""(?:[{_HWS}]*+=[{_HWS}]*+(?:"[^"]*+"|'[^']*+'|[^{_HWS}>"'][^{_HWS}>]*+|(?=>))|(?![{_HWS}]*+=))"""
)
_HTML_TAG_BODY = rf"""/?[A-Za-z][^{_HWS}/>]*+(?:[{_HWS}/]++|{_HTML_ATTR})*+"""
_HTML_MARKUP_RE = re.compile(
    # Comments also end at `<!-->`, `<!--->`, and `--!>`; `<?...`, `<!x...`, and `</ ...` end at the first `>`.
    rf"""<(?:!--(?:-?>|(?:[^-]++|-(?!-!?>))*+--!?>)|(?!!--)[!?][^>]*+>|/(?![A-Za-z])[^>]*+>|{_HTML_TAG_BODY}>)"""
    r"""|(?P<open><[A-Za-z/!?].*+)""",
    re.DOTALL,
)
_HTML_OPEN_TAG_RE = re.compile(
    rf"""<(?P<name>/?[A-Za-z][^{_HWS}/>]*+)(?:[{_HWS}/]++|(?P<attr>{_HTML_ATTR}))*+(?P<rest>.*+)""", re.DOTALL
)
_HTML_ATTR_VALUE_RE = re.compile(rf"""[^{_HWS}/>][^{_HWS}/>=]*+[{_HWS}]*+=[{_HWS}]*+(["']?)""")
_XML_OPEN_QUOTE_RE = re.compile(r"""<(?:[^"'>]++|"[^"]*+"|'[^']*+')*+(["']?)""")
# L-1: Stateless view: a closed comment or a complete quote-aware tag anywhere, whatever came before it, so no unclosed
# or malformed prefix can put the tokenizers above into a state that hides a later split.
_CLOSED_COMMENT = r"<!--(?:-?>|(?:[^-]++|-(?!-!?>))*+--!?>)"
_STATELESS_MARKUP_RE = re.compile(_CLOSED_COMMENT + "|" + _FAST_QTAG_RE.pattern)
# Tokens every grammar above ends at the same `>`. When removing them leaves no `<`, all three views are identical, so
# ordinary documents need one pass instead of three.
_AGREED_MARKUP_RE = re.compile(
    rf"""<(?:/?[A-Za-z][^{_HWS}/<>"'=]*+(?:[{_HWS}]++[^{_HWS}/<>"'=]++=(?:"[^"<]*+"|'[^'<]*+'))*+[{_HWS}]*+/?+>"""
    r"""|!--[^-<>"']*+(?:-[^-<>"']++)*+-->"""
    r"""|\?[^<>"'?]*+(?:(?:"[^"<>]*+"|'[^'<>]*+')[^<>"'?]*+)*+\?>)"""
)
_END_MARK = "\x00"  # opens no token in any grammar; missing afterwards means an unclosed token swallowed the end
_MAX_OPEN_TOKEN_CARRY = 1_024


def _compress_open_xml(token: str) -> str:
    """Replace a long unclosed XML token with a short one that leaves the tokenizer in the same state."""
    if token.startswith("<!--"):
        return "<!--x" + token[-2:]
    if token.startswith("<?"):
        return "<?x" + token[-1:]
    m = _XML_OPEN_QUOTE_RE.match(token)
    return "<a " + (m.group(1) if m else "")


def _compress_open_html(token: str) -> str:
    """Replace a long unclosed HTML token with a short one that leaves the tokenizer in the same state."""
    if token.startswith("<!--"):
        return "<!--x" + token[-3:]
    m = _HTML_OPEN_TAG_RE.match(token)
    if m is None:
        return "<?x"  # `<!`, `<?`, `</ `: ends at the next `>`
    if m.group("rest"):  # attribute whose value has not started or whose quote is still open
        val = _HTML_ATTR_VALUE_RE.match(m.group("rest"))
        return "<a a=" + (val.group(1) if val else "")
    attr = m.group("attr")
    if attr is None:
        return "<a" if m.end("name") == len(token) else "<a "
    trailing = token[m.end("attr") :]
    val = _HTML_ATTR_VALUE_RE.match(attr)
    if val is None:  # a name that may still get its `=`
        return "<a a" if not trailing else ("<a " if "/" in trailing else "<a a ")
    return "<a a=x" if not trailing and not val.group(1) else "<a "


def _strip_markup(pattern: re.Pattern[str], carried: str, chunk: str) -> tuple[str, str]:
    """Remove every token `pattern` matches in ONE pass; return `(text, unclosed trailing token)`.

    `carried` is the unclosed token the previous chunk ended with."""
    text = carried + chunk
    if "<" not in text:
        return text, ""
    if carried and (first := pattern.match(text)) is not None and first.group("open") is not None:
        return "", text  # still the same token: a huge attribute or comment spans this whole chunk
    out = pattern.sub("", text + _END_MARK)
    if out.endswith(_END_MARK):
        return out[:-1], ""
    # The unclosed token is always the last match, so its length is what a second pass that keeps it adds back.
    open_len = len(pattern.sub(r"\g<open>", text)) - len(out)
    return out, text[len(text) - open_len :]


_PADDED_HEX_CHARREF_RE = re.compile(r"&#([xX])0+([0-9A-Fa-f]{1,7})(;?)")
_PADDED_DEC_CHARREF_RE = re.compile(r"&#0+([0-9]{1,7})(;?)")
_LONG_CHARREF_RE = re.compile(r"&#(?:[xX]0*[1-9A-Fa-f][0-9A-Fa-f]{7,}|0*[1-9][0-9]{7,});?")
_TRAILING_PADDED_CHARREF_RE = re.compile(r"^&#([xX]?)0+([0-9A-Fa-f]{0,16})$")
_TRAILING_PARTIAL_ENTITY_RE = re.compile(r"^&(?:#(?:[xX][0-9A-Fa-f]{0,16}|[0-9]{0,16})?|[A-Za-z][A-Za-z0-9]{0,31})?$")
_CDATA_DELIM_RE = re.compile(r"<!\[CDATA\[|\]\]>")
_BOUNDARY_PREFIXES = ("<![CDATA[", "<!--", "-->", "]]>", "<?", "?>")


def _safe_html_unescape(text: str) -> str:
    """L-4 + M-2: Normalize zero-padded numeric charrefs (`&#x0000000041;` -> `&#x41;`, `&#000000065;` -> `&#65;`)
    so credentials encoded with leading zeros are ALWAYS decoded & caught, while dropping truly out-of-range
    (>= 8 significant digits, > 0x10FFFF) charrefs before `html.unescape` to prevent 4300-digit `ValueError`."""
    if "&" not in text:
        return text
    if "&#" in text:
        text = _LONG_CHARREF_RE.sub("", text)
        text = _PADDED_HEX_CHARREF_RE.sub(r"&#\1\2\3", text)
        text = _PADDED_DEC_CHARREF_RE.sub(r"&#\1\2", text)
    try:
        return html.unescape(text)
    except ValueError:
        return text


def _split_entity_carry(text: str) -> tuple[str, str]:
    """L-2: Hold back any trailing incomplete HTML entity or arbitrarily zero-padded numeric charref (`&#000...065`)
    in O(1) memory (collapsing excessive leading zeros to a single `0`) so chunk boundaries never split a charref!"""
    if not text or "&" not in text:
        return text, ""
    amp = text.rfind("&")
    if amp == -1:
        return text, ""
    tail = text[amp:]
    if ";" in tail or "<" in tail or ">" in tail or " " in tail or "\n" in tail:
        return text, ""
    if tail.startswith("&#"):
        mp = _TRAILING_PADDED_CHARREF_RE.match(tail)
        if mp is not None:
            return text[:amp], f"&#{mp.group(1)}0{mp.group(2)}"
    if len(tail) <= 33 and _TRAILING_PARTIAL_ENTITY_RE.match(tail) is not None:
        return text[:amp], tail
    return text, ""


def _split_boundary_carry(text: str) -> tuple[str, str]:
    """M-3 + L-2: Hold back trailing partial markup tokens (`<`, `<!--`, `-->`, `<![CDATA[`, `]]>`, `<?`, `?>`)
    OR incomplete entities/zero-padded charrefs so 256 KB chunk boundaries never split tokens or charrefs!"""
    n = len(text)
    if n == 0:
        return "", ""
    max_hold = min(8, n)
    for k in range(max_hold, 0, -1):
        suf = text[n - k :]
        for tok in _BOUNDARY_PREFIXES:
            if k < len(tok) and tok.startswith(suf):
                return text[: n - k], suf
    if text.endswith("<"):
        return text[:-1], "<"
    return _split_entity_carry(text)


class _IncrementalTextScanner:
    """H-2 + M-3 + L-2 + L-4: Strictly linear O(N) hybrid C-regex + `find` incremental raw + entity + XML/HTML-tag scanner."""

    def __init__(self, encoding: str, *, extra_regex: str = "", byte_offset: int = 0) -> None:
        self._enc = encoding
        self._extra = extra_regex
        self._skip = byte_offset
        self._align = 4 if encoding.lower().startswith("utf-32") else (2 if encoding.lower().startswith("utf-16") else 1)
        self._leftover = b""
        self._boundary_carry = ""
        self._simple_in_tag = False
        self._xml_open = ""
        self._html_open = ""
        # Per view: (last `_SCAN_OVERLAP_BYTES` characters already scanned, trailing incomplete entity).
        self._views: list[tuple[str, str]] = [("", "")] * 5

    def _strip_simple_linear(self, text_chunk: str) -> str:
        work = text_chunk
        if self._simple_in_tag:
            gt = work.find(">")
            if gt == -1:
                return ""
            self._simple_in_tag = False
            work = work[gt + 1 :]
        if "<" not in work:
            return work
        last_gt = work.rfind(">")
        if last_gt == -1:
            lt = work.find("<")
            self._simple_in_tag = True
            return work[:lt]
        head = _FAST_SIMPLE_TAG_RE.sub("", work[: last_gt + 1])
        tail = work[last_gt + 1 :]
        lt_tail = tail.find("<")
        if lt_tail != -1:
            self._simple_in_tag = True
            tail = tail[:lt_tail]
        return head + tail

    def _strip_xml(self, text_chunk: str) -> str:
        out, token = _strip_markup(_XML_MARKUP_RE, self._xml_open, text_chunk)
        self._xml_open = token if len(token) <= _MAX_OPEN_TOKEN_CARRY else _compress_open_xml(token)
        return out

    def _strip_html(self, text_chunk: str) -> str:
        out, token = _strip_markup(_HTML_MARKUP_RE, self._html_open, text_chunk)
        self._html_open = token if len(token) <= _MAX_OPEN_TOKEN_CARRY else _compress_open_html(token)
        return out

    @staticmethod
    def _strip_stateless(text: str) -> str:
        # A `<!--` with no closer behind it would be scanned to the end once per occurrence, so from the first such
        # opener on only tags are matched. No tag here spans a `<`, so the cut never splits one.
        last_close = max(text.rfind("-->"), text.rfind("--!>"))
        cut = text.find("<!--", last_close + 1)
        if cut == -1:
            return _STATELESS_MARKUP_RE.sub("", text)
        return _STATELESS_MARKUP_RE.sub("", text[:cut]) + _FAST_QTAG_RE.sub("", text[cut:])

    def _strip_quote_aware(self, plain: str, as_written: str) -> tuple[str, str, str]:
        """Return the stateless, XML, and HTML5 renderings of one chunk."""
        if not self._xml_open and not self._html_open and plain is as_written:
            first_lt = plain.find("<")
            if first_lt == -1:
                return plain, plain, plain
            if _AGREED_MARKUP_RE.match(plain, first_lt) is not None:
                agreed = _AGREED_MARKUP_RE.sub("", plain)
                if "<" not in agreed:
                    return agreed, agreed, agreed
        return self._strip_stateless(plain), self._strip_xml(plain), self._strip_html(as_written)

    def feed_text(self, text_chunk: str, *, final: bool = False) -> str | None:
        if self._boundary_carry:
            text_chunk = self._boundary_carry + text_chunk
            self._boundary_carry = ""
        if not final:
            text_chunk, self._boundary_carry = _split_boundary_carry(text_chunk)
            # Keep a tag cut by the chunk boundary whole. Only the last `<` can open one that is still incomplete.
            last_lt = text_chunk.rfind("<")
            if (
                last_lt != -1
                and len(text_chunk) - last_lt <= _SCAN_OVERLAP_BYTES
                and not _STATELESS_MARKUP_RE.match(text_chunk, last_lt)
            ):
                self._boundary_carry = text_chunk[last_lt:] + self._boundary_carry
                text_chunk = text_chunk[:last_lt]
            if not text_chunk:
                return None

        # M-3: Unwrap `<![CDATA[` / `]]>` markers so credentials split across CDATA boundaries concatenate cleanly!
        # HTML has no CDATA sections (`<![CDATA[>` is a bogus comment), so its tokenizer sees the text as written.
        plain = text_chunk
        if "<![CDATA[" in text_chunk or "]]>" in text_chunk:
            plain = _CDATA_DELIM_RE.sub("", text_chunk)

        # Views: as written, every `<...>` removed, stateless quote-aware, XML grammar, HTML5 grammar.
        rendered = (
            plain,
            self._strip_simple_linear(plain),
            *self._strip_quote_aware(plain, text_chunk),
        )
        # Well-formed documents render identically in most views, so each distinct (carry, text) is scanned only once.
        done: list[tuple[tuple[str, str], str, tuple[str, str]]] = []
        for i, text in enumerate(rendered):
            state = self._views[i]
            seen = next((d for d in done if d[0] == state and d[1] == text), None)
            if seen is not None:
                self._views[i] = seen[2]
                continue
            carry, entity = state
            body, entity = (entity + text, "") if final else _split_entity_carry(entity + text)
            if body:
                # L-2: Unescape first, then carry DECODED text, so 450-digit padded charrefs straddling 256 KB chunk
                # boundaries retain the full decoded window!
                window = carry + _safe_html_unescape(body)
                blocked = _scan_export(window.encode("utf-8", errors="ignore"), extra_regex=self._extra)
                if blocked:
                    return blocked
                carry = window[-_SCAN_OVERLAP_BYTES:]
            self._views[i] = (carry, entity)
            done.append((state, text, self._views[i]))
        return None

    def finish(self) -> str | None:
        """Scan whatever is still held back at the end of the input (partial markup, entities, the last tag)."""
        if self._boundary_carry or any(entity for _, entity in self._views):
            return self.feed_text("", final=True)
        return None

    def feed(self, raw_chunk: bytes) -> str | None:
        if not raw_chunk:
            return None
        if self._skip:
            if len(raw_chunk) <= self._skip:
                self._skip -= len(raw_chunk)
                return None
            raw_chunk = raw_chunk[self._skip :]
            self._skip = 0
        buf = self._leftover + raw_chunk
        if self._align > 1:
            rem = len(buf) % self._align
            if rem:
                self._leftover = buf[-rem:]
                buf = buf[:-rem]
            else:
                self._leftover = b""
        if not buf:
            return None
        return self.feed_text(buf.decode(self._enc, errors="ignore"))


_UNSAFE_XML_CODECS = frozenset({
    "undefined", "idna", "punycode", "unicode_escape", "unicode-escape", "raw_unicode_escape", "raw-unicode-escape",
    "hex", "hex_codec", "base64", "base64_codec", "bz2", "bz2_codec", "zlib", "zlib_codec",
    "uu", "uu_codec", "quopri", "quopri_codec", "rot_13", "rot13",
})


def _is_safe_text_encoding(enc_name: str) -> bool:
    """L-3: Validate an untrusted XML `encoding="..."` attribute before decoding so `undefined`, `idna`, `punycode`,
    and bytes-to-bytes codecs (`hex`) never raise `UnicodeError` or stall."""
    import codecs

    low = enc_name.strip().lower().replace("-", "_")
    if not low or low in _UNSAFE_XML_CODECS or enc_name.strip().lower() in _UNSAFE_XML_CODECS:
        return False
    try:
        ci = codecs.lookup(enc_name)
        if not getattr(ci, "_is_text_encoding", True):
            return False
        b"a".decode(enc_name, errors="ignore")
    except (LookupError, UnicodeError, TypeError, ValueError):
        return False
    return True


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
    raw_carry = b""
    tail_buf = ZipTailBuffer()
    scanners: list[_IncrementalTextScanner] = []
    init_done = False
    has_wide_bom = False
    utf8_added = False
    nul_added = False
    while True:
        _check_server_abort(deadline, cancel_event)
        room = cap - read_total
        chunk = stream.read(min(_SCAN_CHUNK_BYTES, max(0, room) + 1))
        if not chunk:
            break
        read_total += len(chunk)
        if read_total > cap:
            return "export refused: deliverable exceeds decompressed size limit", read_total, False
        blocked = _scan_export(raw_carry + chunk, extra_regex=extra_regex)
        if blocked:
            return blocked, read_total, False
        prev_raw_carry = raw_carry
        raw_carry = chunk[-_SCAN_OVERLAP_BYTES:]
        tail_buf.push(chunk)

        if not init_done:
            init_done = True
            # L-4: Check 4-byte UTF-32 BOM BEFORE 2-byte UTF-16 BOM!
            if chunk[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
                has_wide_bom = True
                enc = "utf-32-le" if chunk[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
                scanners.append(_IncrementalTextScanner(enc, extra_regex=extra_regex, byte_offset=4))
            elif chunk[:2] in (b"\xff\xfe", b"\xfe\xff"):
                has_wide_bom = True
                enc = "utf-16-le" if chunk[:2] == b"\xff\xfe" else "utf-16-be"
                scanners.append(_IncrementalTextScanner(enc, extra_regex=extra_regex, byte_offset=2))
            else:
                m_enc = _XML_ENC_RE.search(chunk[:256])
                if m_enc:
                    enc_name = m_enc.group(1).decode("ascii", errors="ignore")
                    if enc_name and enc_name.lower() not in ("utf-8", "utf8", "ascii") and _is_safe_text_encoding(enc_name):
                        scanners.append(_IncrementalTextScanner(enc_name, extra_regex=extra_regex))
        new_scanners: list[_IncrementalTextScanner] = []
        # L-1 (v7): ALWAYS attach UTF-8 entity/tag scanner when '&'/'<' appear unless an actual UTF-16/UTF-32 BOM
        # was present (so declaring `encoding="utf-16"` or `encoding="cp037"` on UTF-8 bytes STILL scans UTF-8 entities!).
        if not utf8_added and not has_wide_bom and (b"&" in chunk or b"<" in chunk):
            utf8_added = True
            new_scanners.append(_IncrementalTextScanner("utf-8", extra_regex=extra_regex))
        if not nul_added and b"\x00" in chunk and not any(s._enc.startswith("utf-32") for s in scanners):
            nul_added = True
            for off in (0, 1):
                for enc in ("utf-16-le", "utf-16-be"):
                    new_scanners.append(_IncrementalTextScanner(enc, extra_regex=extra_regex, byte_offset=off))
        for nsc in new_scanners:
            if prev_raw_carry:
                blocked = nsc.feed(prev_raw_carry)
                if blocked:
                    return blocked, read_total, False
            scanners.append(nsc)
        for sc in scanners:
            blocked = sc.feed(chunk)
            if blocked:
                return blocked, read_total, False
    for sc in scanners:
        blocked = sc.finish()
        if blocked:
            return blocked, read_total, False
    return None, read_total, tail_buf.has_eocd()


def _audit_tar_stream(
    tf: tarfile.TarFile,
    *,
    depth: int,
    pstream: _PrefixStream | None = None,
    seekable_bytes: bytes | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> tuple[str | None, int]:
    """Audit every member of a seekable or streaming tar archive in O(1) RAM (H-1, M-1, M-3, L-4).

    Returns `(error_or_None, end_meta_cursor)` so callers can also validate final padding + trailing bytes.
    """
    if depth > MAX_ZIP_SCAN_DEPTH:
        return "workbook export blocked: nested archive depth exceeds limit", 0
    budget_entries = _EXPORT_MAX_ENTRIES
    budget_bytes = _EXPORT_MAX_TOTAL_BYTES
    meta_cursor = 0
    for member in tf:
        _check_server_abort(deadline, cancel_event)
        budget_entries -= 1
        if budget_entries < 0:
            return "workbook export blocked: archive contains too many entries", meta_cursor
        if seekable_bytes is not None:
            meta_bytes: bytes | None = (
                None if (member.offset_data - meta_cursor) > _MAX_TAR_META_GAP else seekable_bytes[meta_cursor : member.offset_data]
            )
        elif pstream is not None:
            meta_bytes = pstream.slice_range(meta_cursor, member.offset_data)
        else:
            meta_bytes = b""
        meta_err = _validate_tar_member_and_meta(member, meta_bytes, prefix="workbook export blocked")
        if meta_err:
            return meta_err, meta_cursor
        meta_cursor = member.offset_data + (member.size if member.isfile() else 0)
        if not member.isfile():
            continue
        cap = min(_EXPORT_MAX_ENTRY_BYTES, budget_bytes)
        if cap < 0:
            return "workbook export blocked: archive exceeds decompressed size limit", meta_cursor
        mf = tf.extractfile(member)
        if mf is None:
            continue
        ext = posixpath.splitext(member.name.rstrip(". "))[1].lower()
        if ext in _DISALLOWED_BINARY_EXCEL_EXTS:
            return (
                (
                    f"workbook export blocked: binary Excel ({ext}) exports are not supported; "
                    "save and export as .xlsx instead"
                ),
                meta_cursor,
            )
        m_expect = ext in _OOXML_EXPORT_EXTS
        is_known = m_expect or ext in _ARCHIVE_EXPORT_EXTS
        head = mf.read(512)
        if len(head) > cap:
            return "workbook export blocked: archive exceeds decompressed size limit", meta_cursor
        budget_bytes -= len(head)
        # M-3: Stream nested uncompressed `.tar` members directly in O(1) RAM without materializing 57 MB!
        if _is_tar_bytes(head) and not m_expect:
            nested_ps = _PrefixStream(
                head,
                mf,
                deadline=deadline,
                cancel_event=cancel_event,
                tar_guard_max_entries=_EXPORT_MAX_ENTRIES,
                tar_guard_max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
            )
            try:
                with tarfile.open(fileobj=nested_ps, mode="r|") as ntf:
                    err, n_end = _audit_tar_stream(
                        ntf,
                        depth=depth + 1,
                        pstream=nested_ps,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if err:
                        return err, meta_cursor
                    ntf_end = ntf.offset
            except _TarHeaderGuardAbort as exc:
                return f"workbook export blocked: {exc}", meta_cursor
            except TimeoutError:
                raise
            except (tarfile.TarError, EOFError, OSError):
                return "workbook export blocked: unreadable tar archive", meta_cursor
            tail_n = nested_ps.tail_from(n_end)
            if b"PK\x05\x06" in tail_n or b"PK\x03\x04" in tail_n:
                return "workbook export blocked: archive contains hidden ZIP payload in tar metadata", meta_cursor
            if nested_ps.tail_from(ntf_end).lstrip(b"\x00"):
                return "workbook export blocked: trailing data after tar archive", meta_cursor
            while True:
                rem = nested_ps.read(262_144)
                if not rem:
                    break
                if rem.lstrip(b"\x00"):
                    return "workbook export blocked: trailing data after tar archive", meta_cursor
            budget_bytes -= max(0, nested_ps.total_read - len(head))
            if budget_bytes < 0:
                return "workbook export blocked: archive exceeds decompressed size limit", meta_cursor
            continue
        # L-5: Skip a prolog of any length. A tar member may come from a forward-only stream, so what was skipped is
        # kept for the audit below, bounded by the same cap as every nested member.
        skipped = bytearray()
        skip_cap = min(_EXPORT_MAX_NESTED_BYTES, cap) - len(head)

        def _keep(chunk: bytes, buf: bytearray = skipped, limit: int = skip_cap) -> None:
            buf.extend(chunk)
            if len(buf) > limit:
                raise ValueError("nested archive member exceeds size limit")

        try:
            is_fodf = not is_known and stream_looks_like_flat_odf(
                head, mf, on_chunk=_keep, deadline=deadline, cancel_event=cancel_event
            )
        except ValueError as exc:
            return f"workbook export blocked: {exc}", meta_cursor
        if skipped:
            budget_bytes -= len(skipped)
            head += bytes(skipped)
            skipped.clear()
        may_be_nested = is_known or is_fodf or head[:4] == b"PK\x03\x04" or _compressed_kind(head) is not None or head.startswith(_OLE2_MAGIC)
        if may_be_nested:
            # M-3: Single-copy read capped at `_EXPORT_MAX_NESTED_BYTES` so nested archives stay well under 512Mi!
            nested_cap = min(_EXPORT_MAX_NESTED_BYTES, cap)
            nested_bytes = _read_bounded_single_copy(
                head, mf, cap=nested_cap, deadline=deadline, cancel_event=cancel_event
            )
            if nested_bytes is None:
                return "workbook export blocked: nested archive member exceeds size limit", meta_cursor
            budget_bytes -= max(0, len(nested_bytes) - len(head))
            err = _audit_exported_archive(
                nested_bytes,
                m_expect,
                expect_tar=(ext in (".tar", ".tgz")),
                depth=depth + 1,
                deadline=deadline,
                cancel_event=cancel_event,
            )
            del nested_bytes
            if err:
                return err, meta_cursor
        else:
            tail = ZipTailBuffer(head)
            read_so_far = len(head)
            while True:
                _check_server_abort(deadline, cancel_event)
                chunk = mf.read(262_144)
                if not chunk:
                    break
                read_so_far += len(chunk)
                budget_bytes -= len(chunk)
                if read_so_far > _EXPORT_MAX_ENTRY_BYTES or budget_bytes < 0:
                    return "workbook export blocked: archive exceeds decompressed size limit", meta_cursor
                tail.push(chunk)
            if tail.has_eocd():
                if seekable_bytes is not None and read_so_far <= _EXPORT_MAX_NESTED_BYTES:
                    mf2 = tf.extractfile(member)
                    if mf2 is not None:
                        err = _audit_exported_archive(
                            mf2.read(_EXPORT_MAX_NESTED_BYTES),
                            False,
                            depth=depth + 1,
                            deadline=deadline,
                            cancel_event=cancel_event,
                        )
                        if err:
                            return err, meta_cursor
                else:
                    return "workbook export blocked: archive member contains hidden ZIP payload", meta_cursor
    return None, meta_cursor


def _audit_exported_archive(
    raw: bytes,
    expect_ooxml: bool,
    *,
    expect_tar: bool = False,
    depth: int = 0,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Universal, O(1)-RAM streaming recursive export auditor covering OOXML, ODF (`.ods`), general ZIPs, `.tar`
    (ustar & v7), `.gz`, `.bz2`, `.xz`, rejecting legacy `.xls`/`.xlsb` and polyglot bytes (H-1, H-2, M-1, M-3, L-4)."""
    _check_server_abort(deadline, cancel_event)
    if depth > MAX_ZIP_SCAN_DEPTH:
        return "workbook export blocked: nested archive depth exceeds limit"
    if raw.startswith(_OLE2_MAGIC):
        return (
            "workbook export blocked: legacy binary Office (.xls/.doc/.ppt) exports are not supported; "
            "save and export as .xlsx/.docx/.pptx instead"
        )

    comp_kind = _compressed_kind(raw)
    if comp_kind is not None:
        try:
            dstream = _BoundedDecompressStream(
                raw,
                comp_kind,
                max_bytes=_EXPORT_MAX_ENTRY_BYTES,
                max_ratio=_EXPORT_MAX_RATIO,
                deadline=deadline,
                cancel_event=cancel_event,
            )
            head = dstream.read(512)
            if _is_tar_bytes(head):
                if expect_ooxml:
                    return "workbook export blocked: file is not a valid OOXML package"
                pstream = _PrefixStream(
                    head,
                    dstream,
                    deadline=deadline,
                    cancel_event=cancel_event,
                    tar_guard_max_entries=_EXPORT_MAX_ENTRIES,
                    tar_guard_max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
                )
                try:
                    with tarfile.open(fileobj=pstream, mode="r|") as tf:
                        err, end_cursor = _audit_tar_stream(
                            tf, depth=depth, pstream=pstream, deadline=deadline, cancel_event=cancel_event
                        )
                        if err:
                            return err
                        tar_end_offset = tf.offset
                except _TarHeaderGuardAbort as exc:
                    return f"workbook export blocked: {exc}"
                except TimeoutError:
                    raise
                except (tarfile.TarError, EOFError, OSError):
                    return "workbook export blocked: unreadable tar archive"
                pad_tail = pstream.tail_from(end_cursor)
                if b"PK\x05\x06" in pad_tail or b"PK\x03\x04" in pad_tail:
                    return "workbook export blocked: archive contains hidden ZIP payload in tar metadata"
                if pstream.tail_from(tar_end_offset).lstrip(b"\x00"):
                    return "workbook export blocked: trailing data after tar archive"
                while True:
                    rem = pstream.read(262_144)
                    if not rem:
                        break
                    if rem.lstrip(b"\x00"):
                        return "workbook export blocked: trailing data after tar archive"
                return None
            if expect_tar:
                return "workbook export blocked: unreadable tar archive"
            # L-5: Skip a prolog of any length, then decompress again from the start for the audit (nothing retained).
            tail = ZipTailBuffer(head)
            is_fodf = not expect_ooxml and stream_looks_like_flat_odf(
                head, dstream, on_chunk=tail.push, deadline=deadline, cancel_event=cancel_event
            )
            if is_fodf:
                head = b""
                dstream = _BoundedDecompressStream(
                    raw,
                    comp_kind,
                    max_bytes=_EXPORT_MAX_ENTRY_BYTES,
                    max_ratio=_EXPORT_MAX_RATIO,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
            if expect_ooxml or is_fodf or head[:4] == b"PK\x03\x04" or _compressed_kind(head) is not None or head.startswith(_OLE2_MAGIC):
                nested_bytes = _read_bounded_single_copy(
                    head,
                    dstream,
                    cap=_EXPORT_MAX_NESTED_BYTES if depth >= 1 else _EXPORT_MAX_ENTRY_BYTES,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if nested_bytes is None:
                    return "workbook export blocked: compressed archive exceeds size limit"
                return _audit_exported_archive(
                    nested_bytes, expect_ooxml or is_fodf, depth=depth + 1, deadline=deadline, cancel_event=cancel_event
                )
            while True:
                chunk = dstream.read(262_144)
                if not chunk:
                    break
                tail.push(chunk)
            if tail.has_eocd():
                return "workbook export blocked: compressed file contains hidden ZIP payload"
            return None
        except TimeoutError as exc:
            return f"workbook export blocked: {exc}"
        except ValueError as exc:
            return f"workbook export blocked: unreadable or oversized compressed archive ({exc})"

    if _is_tar_bytes(raw):
        if expect_ooxml:
            return "workbook export blocked: file is not a valid OOXML package"
        pre_err = _precheck_tar_bytes(
            raw,
            max_entries=_EXPORT_MAX_ENTRIES,
            max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
            strict_polyglot=True,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if pre_err:
            return f"workbook export blocked: {pre_err}"
        try:
            with tarfile.open(fileobj=io.BytesIO(raw), mode="r:") as tf:
                err, end_cursor = _audit_tar_stream(
                    tf, depth=depth, seekable_bytes=raw, deadline=deadline, cancel_event=cancel_event
                )
                if err:
                    return err
                if b"PK\x05\x06" in raw[end_cursor:] or b"PK\x03\x04" in raw[end_cursor:]:
                    return "workbook export blocked: archive contains hidden ZIP payload in tar metadata"
                if raw[tf.offset :].lstrip(b"\x00"):
                    return "workbook export blocked: trailing data after tar archive"
        except TimeoutError as exc:
            return f"workbook export blocked: {exc}"
        except (tarfile.TarError, EOFError, OSError):
            return "workbook export blocked: unreadable tar archive"
        return None

    if expect_tar:
        return "workbook export blocked: unreadable tar archive"

    if _is_zip_bytes(raw):
        return audit_ooxml_zip_stream(
            raw,
            expect_ooxml=expect_ooxml,
            max_input_bytes=100_000_000,
            max_entries=_EXPORT_MAX_ENTRIES,
            max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
            max_total_bytes=_EXPORT_MAX_TOTAL_BYTES,
            max_ratio=_EXPORT_MAX_RATIO,
            deadline=deadline,
            cancel_event=cancel_event,
            on_nested=lambda name, nested_raw, nested_expect: (
                f"workbook export blocked: binary Excel ({posixpath.splitext(name.rstrip('. '))[1].lower()}) exports are not supported; save and export as .xlsx instead"
                if posixpath.splitext(name.rstrip(". "))[1].lower() in _DISALLOWED_BINARY_EXCEL_EXTS
                else _audit_exported_archive(
                    nested_raw,
                    nested_expect,
                    expect_tar=(posixpath.splitext(name.rstrip(". "))[1].lower() in (".tar", ".tgz")),
                    depth=depth + 1,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
            ),
        )

    # L-2 + M-4 + L-3: Audit flat OpenDocument XML (`.fods`, `.fodt`, `.fodp`, `.fodg`, or renamed `.xml`) directly!
    if looks_like_flat_odf_bytes(raw):
        return audit_odf_flat_xml(raw, deadline=deadline, cancel_event=cancel_event)

    return "workbook export blocked: file is not a valid OOXML package" if expect_ooxml else None


def _scan_text_stream_xml_stripped(
    text_chunks_iter,
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Stream-scan non-overlapping decoded chunks across raw/entity, simple-tag, and quote/comment-aware views in O(N)."""
    scanner = _IncrementalTextScanner("utf-8", extra_regex=extra_regex)
    for text_chunk in text_chunks_iter:
        _check_server_abort(deadline, cancel_event)
        blocked = scanner.feed_text(text_chunk)
        if blocked:
            return blocked
    return scanner.finish()


def _iter_decoded_chunks(
    data: bytes,
    encoding: str,
    *,
    byte_offset: int = 0,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
):
    """Yield strictly NON-OVERLAPPING decoded chunks (chunk-boundary stitching is handled by `carry` alone!)."""
    step = _SCAN_CHUNK_BYTES
    n = len(data)
    pos = byte_offset
    is_utf16 = encoding.lower().startswith("utf-16")
    is_utf32 = encoding.lower().startswith("utf-32")
    align = 4 if is_utf32 else (2 if is_utf16 else 1)
    while pos < n:
        _check_server_abort(deadline, cancel_event)
        end = min(n, pos + step)
        if align > 1 and end < n:
            end -= (end - byte_offset) % align
        chunk = data[pos:end]
        if align > 1:
            rem = len(chunk) % align
            if rem:
                chunk = chunk[:-rem]
        if chunk:
            yield chunk.decode(encoding, errors="ignore")
        if end <= pos:
            break
        pos = end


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
    # 1. Raw byte scan in bounded chunks (zero extra multi-MB copies)
    blocked = _scan_export(data, extra_regex=extra_regex)
    if blocked:
        return blocked

    # 2. BOM-detected UTF-32 BEFORE UTF-16 (L-4: UTF-32-LE `\xff\xfe\x00\x00` shares prefix `\xff\xfe`!)
    if data[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
        enc = "utf-32-le" if data[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded_chunks(data, enc, byte_offset=4, deadline=deadline, cancel_event=cancel_event),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        enc = "utf-16-le" if data[:2] == b"\xff\xfe" else "utf-16-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded_chunks(data, enc, byte_offset=2, deadline=deadline, cancel_event=cancel_event),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )

    # 3. Declared XML encoding header (if non-UTF-8)
    m_enc = _XML_ENC_RE.search(data[:256])
    if m_enc:
        enc_name = m_enc.group(1).decode("ascii", errors="ignore")
        if enc_name and enc_name.lower() not in ("utf-8", "utf8", "ascii") and _is_safe_text_encoding(enc_name):
            try:
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded_chunks(data, enc_name, deadline=deadline, cancel_event=cancel_event),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
            except (LookupError, UnicodeError, TypeError, ValueError):
                pass

    # 4. UTF-8 entity + arbitrary-length XML tag scan (only when XML/entity markers exist!)
    if b"&" in data or b"<" in data:
        blocked = _scan_text_stream_xml_stripped(
            _iter_decoded_chunks(data, "utf-8", deadline=deadline, cancel_event=cancel_event),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if blocked:
            return blocked

    # 5. NUL-interleaved UTF-16LE / UTF-16BE (e.g. `.xlsb` BIFF12 sharedStrings.bin without BOM) and BOM-less UTF-32!
    if b"\x00" in data:
        for offset in (0, 1):
            for enc in ("utf-16-le", "utf-16-be"):
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded_chunks(data, enc, byte_offset=offset, deadline=deadline, cancel_event=cancel_event),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
        if b"\x00\x00" in data:
            for offset in (0, 1, 2, 3):
                for enc in ("utf-32-le", "utf-32-be"):
                    blocked = _scan_text_stream_xml_stripped(
                        _iter_decoded_chunks(data, enc, byte_offset=offset, deadline=deadline, cancel_event=cancel_event),
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if blocked:
                        return blocked
    return None


_STREAM_MAGIC: dict[str, bytes] = {"gzip": b"\x1f\x8b", "bz2": b"BZh", "xz": b"\xfd7zXZ\x00"}


def _decompress_bounded(data: bytes, kind: Literal["gzip", "bz2", "xz"], cap: int) -> bytes | None:
    """Decompress EVERY concatenated gzip/bz2/xz stream up to `cap` bytes; None if it exceeds cap or is corrupt.

    Trailing non-stream bytes are not decompressed here: `_scan_payload` always scans the raw outer bytes."""
    out = bytearray()
    rest = data
    try:
        while rest.startswith(_STREAM_MAGIC[kind]):
            room = cap - len(out) + 1
            if kind == "gzip":
                dec = zlib.decompressobj(16 + zlib.MAX_WBITS)
                out.extend(dec.decompress(rest, room))
            elif kind == "bz2":
                dec = bz2.BZ2Decompressor()
                out.extend(dec.decompress(rest, max_length=room))
            else:
                dec = lzma.LZMADecompressor()
                out.extend(dec.decompress(rest, max_length=room))
            if len(out) > cap:
                return None
            if not dec.eof:
                return None
            rest = dec.unused_data.lstrip(b"\x00")
        if rest:
            return None
        return bytes(out)
    except (zlib.error, OSError, EOFError, lzma.LZMAError):
        return None


def _scan_tar_stream_dlp(
    tf: tarfile.TarFile,
    *,
    extra_regex: str,
    depth: int,
    budget: list[int],
    max_entries: int,
    max_entry_bytes: int,
    max_total_bytes: int,
    max_ratio: int,
    pstream: _PrefixStream | None = None,
    seekable_bytes: bytes | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    strict_polyglot: bool = True,
) -> tuple[str | None, int]:
    """Streaming DLP scan of EVERY byte & member of a seekable or streaming tar archive (H-1, H-4, M-1, M-3)."""
    if depth > MAX_ZIP_SCAN_DEPTH:
        return "export refused: deliverable archive nesting exceeds limit", 0
    meta_cursor = 0
    for member in tf:
        _check_server_abort(deadline, cancel_event)
        budget[0] -= 1
        if budget[0] < 0:
            return "export refused: archive contains too many entries", meta_cursor
        if seekable_bytes is not None:
            meta_bytes: bytes | None = (
                None if (member.offset_data - meta_cursor) > _MAX_TAR_META_GAP else seekable_bytes[meta_cursor : member.offset_data]
            )
        elif pstream is not None:
            meta_bytes = pstream.slice_range(meta_cursor, member.offset_data)
        else:
            meta_bytes = b""
        meta_err = _validate_tar_member_and_meta(
            member,
            meta_bytes,
            prefix="export refused",
            dlp_extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if meta_err:
            return meta_err, meta_cursor
        meta_cursor = member.offset_data + (member.size if member.isfile() else 0)
        if not member.isfile():
            continue
        cap = min(max_entry_bytes, budget[1])
        if cap < 0:
            return "export refused: archive exceeds decompressed size limit", meta_cursor
        f = tf.extractfile(member)
        if f is None:
            continue
        head = f.read(512)
        if len(head) > cap:
            return "export refused: archive exceeds decompressed size limit", meta_cursor
        # M-3: Stream nested uncompressed `.tar` members directly in O(1) RAM!
        if _is_tar_bytes(head):
            nested_ps = _PrefixStream(
                head,
                f,
                deadline=deadline,
                cancel_event=cancel_event,
                dlp_extra_regex=extra_regex,
                tar_guard_max_entries=max_entries,
                tar_guard_max_entry_bytes=max_entry_bytes,
                tar_guard_strict_polyglot=strict_polyglot,
            )
            try:
                with tarfile.open(fileobj=nested_ps, mode="r|") as ntf:
                    blocked_n, n_end = _scan_tar_stream_dlp(
                        ntf,
                        extra_regex=extra_regex,
                        depth=depth + 1,
                        budget=budget,
                        max_entries=max_entries,
                        max_entry_bytes=max_entry_bytes,
                        max_total_bytes=max_total_bytes,
                        max_ratio=max_ratio,
                        pstream=nested_ps,
                        deadline=deadline,
                        cancel_event=cancel_event,
                        strict_polyglot=strict_polyglot,
                    )
                    if blocked_n:
                        return blocked_n, meta_cursor
                    ntf_end = ntf.offset
            except _TarDlpAbort as exc:
                return str(exc), meta_cursor
            except _TarHeaderGuardAbort as exc:
                return f"export refused: {exc}", meta_cursor
            except TimeoutError:
                raise
            except (tarfile.TarError, EOFError, OSError):
                return "export refused: unreadable archive", meta_cursor
            tail_n = nested_ps.tail_from(n_end)
            if b"PK\x05\x06" in tail_n or b"PK\x03\x04" in tail_n:
                return "export refused: archive contains hidden ZIP payload in tar metadata", meta_cursor
            if strict_polyglot and nested_ps.tail_from(ntf_end).lstrip(b"\x00"):
                return "export refused: trailing data after tar archive", meta_cursor
            while True:
                rem = nested_ps.read(262_144)
                if not rem:
                    break
                if strict_polyglot and rem.lstrip(b"\x00"):
                    return "export refused: trailing data after tar archive", meta_cursor
            continue
        if head[:4] == b"PK\x03\x04" or _compressed_kind(head) is not None:
            nested_cap = min(_EXPORT_MAX_NESTED_BYTES, cap)
            nested_bytes = _read_bounded_single_copy(
                head, f, cap=nested_cap, deadline=deadline, cancel_event=cancel_event
            )
            if nested_bytes is None:
                return "export refused: nested archive member exceeds size limit", meta_cursor
            budget[1] -= len(nested_bytes)
            blocked_m = _scan_payload(
                nested_bytes,
                extra_regex=extra_regex,
                _depth=depth + 1,
                _budget=budget,
                max_entries=max_entries,
                max_entry_bytes=max_entry_bytes,
                max_total_bytes=max_total_bytes,
                max_ratio=max_ratio,
                deadline=deadline,
                cancel_event=cancel_event,
                strict_polyglot=strict_polyglot,
            )
            del nested_bytes
            if blocked_m:
                return blocked_m, meta_cursor
        else:
            blocked_s, nread, saw_eocd = _scan_stream_normalized(
                _PrefixStream(head, f, keep_tail=0, deadline=deadline, cancel_event=cancel_event),
                cap=cap,
                extra_regex=extra_regex,
                deadline=deadline,
                cancel_event=cancel_event,
            )
            if blocked_s:
                return blocked_s, meta_cursor
            budget[1] -= nread
            if saw_eocd:
                if seekable_bytes is not None and nread <= _EXPORT_MAX_NESTED_BYTES:
                    f2 = tf.extractfile(member)
                    if f2 is not None:
                        nested_b = f2.read(nread)
                        blocked_z = _scan_payload(
                            nested_b,
                            extra_regex=extra_regex,
                            _depth=depth + 1,
                            _budget=budget,
                            max_entries=max_entries,
                            max_entry_bytes=max_entry_bytes,
                            max_total_bytes=max_total_bytes,
                            max_ratio=max_ratio,
                            deadline=deadline,
                            cancel_event=cancel_event,
                            strict_polyglot=strict_polyglot,
                        )
                        if blocked_z:
                            return blocked_z, meta_cursor
                elif strict_polyglot:
                    return "export refused: archive member contains hidden ZIP payload", meta_cursor
    return None, meta_cursor


def _scan_payload(
    data: bytes,
    *,
    extra_regex: str = "",
    _depth: int = 0,
    _budget: list[int] | None = None,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    strict_polyglot: bool = True,
) -> str | None:
    """Universal streaming recursive DLP scanner for exports & deliverables: handles EOCD/prefixed ZIPs,
    gzip, bz2, xz, ustar & v7 tarballs, nested OOXML embeddings, UTF-32/UTF-16, XML entities, full tar metadata
    scanning, and rejects trailing polyglot data on exports (while scanning trailing bytes on snapshots, L-4)."""
    _check_server_abort(deadline, cancel_event)
    if _depth > MAX_ZIP_SCAN_DEPTH:
        return "export refused: deliverable archive nesting exceeds limit"
    budget = _budget if _budget is not None else [max_entries, max_total_bytes]

    comp_kind = _compressed_kind(data)
    is_tar = _is_tar_bytes(data) if comp_kind is None else False
    if comp_kind is not None or is_tar:
        outer_blocked = _scan_export_normalized(
            data, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
        )
        if outer_blocked:
            return outer_blocked

    if comp_kind is not None:
        cap = min(max_entry_bytes, budget[1])
        if cap <= 0:
            return "export refused: deliverable exceeds decompressed size limit"
        try:
            dstream = _BoundedDecompressStream(
                data,
                comp_kind,
                max_bytes=cap,
                max_ratio=max_ratio,
                deadline=deadline,
                cancel_event=cancel_event,
                strict_polyglot=strict_polyglot,
            )
            head = dstream.read(512)
            if _is_tar_bytes(head):
                pstream = _PrefixStream(
                    head,
                    dstream,
                    deadline=deadline,
                    cancel_event=cancel_event,
                    dlp_extra_regex=extra_regex,
                    tar_guard_max_entries=max_entries,
                    tar_guard_max_entry_bytes=max_entry_bytes,
                    tar_guard_strict_polyglot=strict_polyglot,
                )
                try:
                    with tarfile.open(fileobj=pstream, mode="r|") as tf:
                        blocked_t, end_cursor = _scan_tar_stream_dlp(
                            tf,
                            extra_regex=extra_regex,
                            depth=_depth,
                            budget=budget,
                            max_entries=max_entries,
                            max_entry_bytes=max_entry_bytes,
                            max_total_bytes=max_total_bytes,
                            max_ratio=max_ratio,
                            pstream=pstream,
                            deadline=deadline,
                            cancel_event=cancel_event,
                            strict_polyglot=strict_polyglot,
                        )
                        if blocked_t:
                            return blocked_t
                        tar_end_offset = tf.offset
                except _TarDlpAbort as exc:
                    return str(exc)
                except _TarHeaderGuardAbort as exc:
                    return f"export refused: {exc}"
                except TimeoutError:
                    raise
                except (tarfile.TarError, EOFError, OSError):
                    return "export refused: unreadable archive"
                pad_tail = pstream.tail_from(end_cursor)
                if b"PK\x05\x06" in pad_tail or b"PK\x03\x04" in pad_tail:
                    return "export refused: archive contains hidden ZIP payload in tar metadata"
                if pad_tail:
                    b_pad = _scan_export_normalized(
                        pad_tail, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                    )
                    if b_pad:
                        return b_pad
                if strict_polyglot and pstream.tail_from(tar_end_offset).lstrip(b"\x00"):
                    return "export refused: trailing data after tar archive"
                while True:
                    rem = pstream.read(262_144)
                    if not rem:
                        break
                    if strict_polyglot and rem.lstrip(b"\x00"):
                        return "export refused: trailing data after tar archive"
                if not strict_polyglot and dstream.trailing_offset is not None:
                    return _scan_payload(
                        data[dstream.trailing_offset :],
                        extra_regex=extra_regex,
                        _depth=_depth + 1,
                        _budget=budget,
                        max_entries=max_entries,
                        max_entry_bytes=max_entry_bytes,
                        max_total_bytes=max_total_bytes,
                        max_ratio=max_ratio,
                        deadline=deadline,
                        cancel_event=cancel_event,
                        strict_polyglot=False,
                    )
                return None
            if head[:4] == b"PK\x03\x04" or _compressed_kind(head) is not None:
                inner = _read_bounded_single_copy(
                    head,
                    dstream,
                    cap=min(_EXPORT_MAX_NESTED_BYTES, cap) if _depth >= 1 else cap,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if inner is None:
                    return "export refused: deliverable exceeds decompressed size limit"
                budget[1] -= len(inner)
                b_in = _scan_payload(
                    inner,
                    extra_regex=extra_regex,
                    _depth=_depth + 1,
                    _budget=budget,
                    max_entries=max_entries,
                    max_entry_bytes=max_entry_bytes,
                    max_total_bytes=max_total_bytes,
                    max_ratio=max_ratio,
                    deadline=deadline,
                    cancel_event=cancel_event,
                    strict_polyglot=strict_polyglot,
                )
                if b_in:
                    return b_in
                if not strict_polyglot and dstream.trailing_offset is not None:
                    return _scan_payload(
                        data[dstream.trailing_offset :],
                        extra_regex=extra_regex,
                        _depth=_depth + 1,
                        _budget=budget,
                        max_entries=max_entries,
                        max_entry_bytes=max_entry_bytes,
                        max_total_bytes=max_total_bytes,
                        max_ratio=max_ratio,
                        deadline=deadline,
                        cancel_event=cancel_event,
                        strict_polyglot=False,
                    )
                return None
            blocked_s, nread, saw_eocd = _scan_stream_normalized(
                _PrefixStream(head, dstream, keep_tail=0, deadline=deadline, cancel_event=cancel_event),
                cap=cap,
                extra_regex=extra_regex,
                deadline=deadline,
                cancel_event=cancel_event,
            )
            if blocked_s:
                return blocked_s
            budget[1] -= nread
            if saw_eocd:
                if strict_polyglot:
                    return "export refused: compressed file contains hidden ZIP payload"
                if nread <= _EXPORT_MAX_NESTED_BYTES:
                    d2 = _BoundedDecompressStream(
                        data,
                        comp_kind,
                        max_bytes=nread,
                        max_ratio=max_ratio,
                        deadline=deadline,
                        cancel_event=cancel_event,
                        strict_polyglot=False,
                    )
                    inner_z = d2.read(nread + 1)
                    if _is_zip_bytes(inner_z):
                        b_z = _scan_zip_xml(
                            inner_z,
                            extra_regex=extra_regex,
                            _depth=_depth + 1,
                            _budget=budget,
                            max_entries=max_entries,
                            max_entry_bytes=max_entry_bytes,
                            max_total_bytes=max_total_bytes,
                            max_ratio=max_ratio,
                            deadline=deadline,
                            cancel_event=cancel_event,
                            strict_polyglot=False,
                        )
                        if b_z:
                            return b_z
            if not strict_polyglot and dstream.trailing_offset is not None:
                return _scan_payload(
                    data[dstream.trailing_offset :],
                    extra_regex=extra_regex,
                    _depth=_depth + 1,
                    _budget=budget,
                    max_entries=max_entries,
                    max_entry_bytes=max_entry_bytes,
                    max_total_bytes=max_total_bytes,
                    max_ratio=max_ratio,
                    deadline=deadline,
                    cancel_event=cancel_event,
                    strict_polyglot=False,
                )
            return None
        except TimeoutError as exc:
            return f"export refused: {exc}"
        except _TarDlpAbort as exc:
            return str(exc)
        except _TarHeaderGuardAbort as exc:
            return f"export refused: {exc}"
        except ValueError as exc:
            return f"export refused: unreadable or oversized compressed archive ({exc})"

    # Uncompressed POSIX or v7 tar archive
    if is_tar:
        pre_err = _precheck_tar_bytes(
            data,
            max_entries=max_entries,
            max_entry_bytes=max_entry_bytes,
            strict_polyglot=strict_polyglot,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if pre_err:
            return f"export refused: {pre_err}"
        try:
            with tarfile.open(fileobj=io.BytesIO(data), mode="r:") as tf:
                blocked_t, end_cursor = _scan_tar_stream_dlp(
                    tf,
                    extra_regex=extra_regex,
                    depth=_depth,
                    budget=budget,
                    max_entries=max_entries,
                    max_entry_bytes=max_entry_bytes,
                    max_total_bytes=max_total_bytes,
                    max_ratio=max_ratio,
                    seekable_bytes=data,
                    deadline=deadline,
                    cancel_event=cancel_event,
                    strict_polyglot=strict_polyglot,
                )
                if blocked_t:
                    return blocked_t
                if strict_polyglot and (b"PK\x05\x06" in data[end_cursor:] or b"PK\x03\x04" in data[end_cursor:]):
                    return "export refused: archive contains hidden ZIP payload in tar metadata"
                trailing = data[tf.offset :]
                if trailing.lstrip(b"\x00"):
                    if strict_polyglot:
                        return "export refused: trailing data after tar archive"
                    return _scan_payload(
                        trailing,
                        extra_regex=extra_regex,
                        _depth=_depth + 1,
                        _budget=budget,
                        max_entries=max_entries,
                        max_entry_bytes=max_entry_bytes,
                        max_total_bytes=max_total_bytes,
                        max_ratio=max_ratio,
                        deadline=deadline,
                        cancel_event=cancel_event,
                        strict_polyglot=False,
                    )
            return None
        except TimeoutError as exc:
            return f"export refused: {exc}"
        except (tarfile.TarError, EOFError, OSError):
            return "export refused: unreadable archive"

    if _is_zip_bytes(data):
        outer_blocked = _scan_export_normalized(
            data, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
        )
        if outer_blocked:
            return outer_blocked
        return _scan_zip_xml(
            data,
            extra_regex=extra_regex,
            _depth=_depth,
            _budget=budget,
            max_entries=max_entries,
            max_entry_bytes=max_entry_bytes,
            max_total_bytes=max_total_bytes,
            max_ratio=max_ratio,
            deadline=deadline,
            cancel_event=cancel_event,
            strict_polyglot=strict_polyglot,
        )

    return _scan_export_normalized(data, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event)


MAX_SNAPSHOT_MEMBERS = MAX_ARCHIVE_ENTRIES
MAX_SNAPSHOT_FILE_BYTES = MAX_ARCHIVE_ENTRY_BYTES
MAX_SNAPSHOT_TOTAL_BYTES = MAX_ARCHIVE_TOTAL_BYTES


def _scan_tar_gz(archive: bytes, *, extra_regex: str = "") -> str | None:
    """Inspect every member inside a snapshot tarball with strict zip-bomb, TarSlip, link, and credential bounds."""
    blocked, _, _ = _inspect_tar_gz(archive, extra_regex=extra_regex)
    return blocked


def _inspect_tar_gz(
    archive: bytes,
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> tuple[str | None, str, int]:
    """H-5 + M-4: Stream-inspect snapshot `.tar.gz` through `_BoundedDecompressStream` + `_PrefixStream`
    (blocking GNU longname 3.2 GB / PAX 1.2 GB bombs at byte 512, global PAX `size=0`, gzip header comments,
    tar `uname`/metadata credentials, trailing bytes after tar EOF / gzip stream, and `eyJ` timeout floods!)."""
    _check_server_abort(deadline, cancel_event)
    # M-4: Scan outer compressed bytes (catches credentials in gzip header FCOMMENT/FNAME/FEXTRA!).
    outer_blocked = _scan_export_normalized(
        archive, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
    )
    if outer_blocked:
        return outer_blocked, "", 0
    if _compressed_kind(archive) != "gzip":
        return "export refused: unreadable snapshot archive", "", 0

    budget = [MAX_SNAPSHOT_MEMBERS, MAX_SNAPSHOT_TOTAL_BYTES]
    total_bytes = 0
    file_digests: list[tuple[str, int, str]] = []
    try:
        dstream = _BoundedDecompressStream(
            archive,
            "gzip",
            # L-2: Allow tar 512-byte headers + padding overhead on the stream while enforcing exact 50 MB
            # `MAX_SNAPSHOT_TOTAL_BYTES` on actual file payload bytes via `budget[1]`!
            max_bytes=MAX_SNAPSHOT_TOTAL_BYTES + MAX_SNAPSHOT_MEMBERS * 1024 + 65_536,
            # M-3: Ordinary repetitive CSVs in snapshots compress >100:1 while staying well under the 10 MB/file &
            # 50 MB total decompressed byte caps, so enforce byte limits & deadline rather than a 100:1 ratio cliff!
            max_ratio=10_000,
            deadline=deadline,
            cancel_event=cancel_event,
            strict_polyglot=True,
        )
        head = dstream.read(512)
        if not _is_tar_bytes(head):
            return "export refused: unreadable snapshot archive", "", 0
        pstream = _PrefixStream(
            head,
            dstream,
            deadline=deadline,
            cancel_event=cancel_event,
            dlp_extra_regex=extra_regex,
            tar_guard_max_entries=MAX_SNAPSHOT_MEMBERS,
            tar_guard_max_entry_bytes=MAX_SNAPSHOT_FILE_BYTES,
            tar_guard_strict_polyglot=True,
        )
        meta_cursor = 0
        with tarfile.open(fileobj=pstream, mode="r|") as tf:
            for member in tf:
                _check_server_abort(deadline, cancel_event)
                budget[0] -= 1
                if budget[0] < 0:
                    return "export refused: snapshot contains too many files", "", 0
                meta_bytes = pstream.slice_range(meta_cursor, member.offset_data)
                err = _validate_tar_member_and_meta(
                    member,
                    meta_bytes,
                    prefix="export refused",
                    dlp_extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if err:
                    return err, "", 0
                norm = posixpath.normpath(member.name)
                if member.name.startswith("/") or norm == ".." or norm.startswith("../"):
                    return "export refused: snapshot contains unsafe path", "", 0
                if not member.isfile():
                    meta_cursor = member.offset_data
                    continue
                if member.size > MAX_SNAPSHOT_FILE_BYTES:
                    return "export refused: snapshot member exceeds size limit", "", 0
                if budget[1] < 0:
                    return "export refused: snapshot exceeds decompressed size limit", "", 0
                f = tf.extractfile(member)
                if f is None:
                    meta_cursor = member.offset_data
                    continue
                cap = min(MAX_SNAPSHOT_FILE_BYTES, budget[1])
                chunk = f.read(cap + 1)
                if len(chunk) > cap:
                    return "export refused: snapshot exceeds decompressed size limit", "", 0
                meta_cursor = member.offset_data + ((member.size + 511) // 512) * 512
                budget[1] -= len(chunk)
                total_bytes += len(chunk)
                blocked = _scan_payload(
                    chunk,
                    extra_regex=extra_regex,
                    _depth=1,
                    _budget=budget,
                    max_ratio=10_000,
                    deadline=deadline,
                    cancel_event=cancel_event,
                    strict_polyglot=False,
                )
                if blocked:
                    return blocked, "", 0
                file_digests.append((norm, len(chunk), hashlib.sha256(chunk).hexdigest()))
            tar_end_offset = tf.offset
        # Drain remaining padding/EOF blocks so `_PrefixStream` scans & rejects trailing data after tar/gzip EOF!
        pad_tail = pstream.tail_from(meta_cursor)
        if pad_tail:
            b_pad = _scan_export_normalized(
                pad_tail, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
            )
            if b_pad:
                return b_pad, "", 0
        if pstream.tail_from(tar_end_offset).lstrip(b"\x00"):
            return "export refused: trailing data after snapshot archive", "", 0
        while True:
            rem = pstream.read(262_144)
            if not rem:
                break
            if rem.lstrip(b"\x00"):
                return "export refused: trailing data after snapshot archive", "", 0
    except _TarDlpAbort as exc:
        return str(exc), "", 0
    except _TarHeaderGuardAbort as exc:
        return f"export refused: {exc}", "", 0
    except TimeoutError as exc:
        return f"export refused: {exc}", "", 0
    except ValueError as exc:
        msg = str(exc)
        if "size limit" in msg or "ratio" in msg or "too many" in msg:
            return f"export refused: {msg}", "", 0
        return "export refused: unreadable snapshot archive", "", 0
    except (tarfile.TarError, zlib.error, EOFError, OSError):
        return "export refused: unreadable snapshot archive", "", 0
    h = hashlib.sha256()
    for name, sz, fh in sorted(file_digests):
        h.update(f"{name}\0{sz}\0{fh}\n".encode("utf-8", errors="surrogateescape"))
    return None, "sha256:" + h.hexdigest(), total_bytes


def _scan_bytes_decoded_views(
    raw: bytes,
    *,
    extra_regex: str = "",
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Run UTF-32/UTF-16/XML-encoding/UTF-8 markup-stripped DLP checks over an already-decompressed entry."""
    if not raw:
        return None
    first_chunk = raw[:512]
    has_xml_or_ent = b"&" in raw or b"<" in raw
    has_nul = b"\x00" in raw

    def _iter_decoded(enc: str, *, byte_offset: int = 0):
        align = 4 if enc.lower().startswith("utf-32") else (2 if enc.lower().startswith("utf-16") else 1)
        leftover = b""
        pos = byte_offset
        n = len(raw)
        while pos < n:
            _check_server_abort(deadline, cancel_event)
            raw_c = raw[pos : pos + _SCAN_CHUNK_BYTES]
            pos += _SCAN_CHUNK_BYTES
            buf = leftover + raw_c
            if align > 1:
                rem = len(buf) % align
                if rem:
                    leftover = buf[-rem:]
                    buf = buf[:-rem]
                else:
                    leftover = b""
            if buf:
                yield buf.decode(enc, errors="ignore")

    if first_chunk[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
        bom_enc = "utf-32-le" if first_chunk[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded(bom_enc, byte_offset=4),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
    if first_chunk[:2] in (b"\xff\xfe", b"\xfe\xff"):
        bom_enc = "utf-16-le" if first_chunk[:2] == b"\xff\xfe" else "utf-16-be"
        return _scan_text_stream_xml_stripped(
            _iter_decoded(bom_enc, byte_offset=2),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
    m_enc = _XML_ENC_RE.search(first_chunk[:256])
    if m_enc:
        enc_name = m_enc.group(1).decode("ascii", errors="ignore")
        if enc_name and enc_name.lower() not in ("utf-8", "utf8", "ascii") and _is_safe_text_encoding(enc_name):
            try:
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded(enc_name),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
            except (LookupError, UnicodeError, TypeError, ValueError):
                pass
    if has_xml_or_ent:
        blocked = _scan_text_stream_xml_stripped(
            _iter_decoded("utf-8"),
            extra_regex=extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if blocked:
            return blocked
    if has_nul:
        for offset in (0, 1):
            for enc in ("utf-16-le", "utf-16-be"):
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded(enc, byte_offset=offset),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked:
                    return blocked
        if b"\x00\x00" in raw:
            for offset in (0, 1, 2, 3):
                for enc in ("utf-32-le", "utf-32-be"):
                    blocked = _scan_text_stream_xml_stripped(
                        _iter_decoded(enc, byte_offset=offset),
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if blocked:
                        return blocked
    return None


def _scan_zip_xml(
    archive: bytes,
    *,
    extra_regex: str = "",
    _depth: int = 0,
    _budget: list[int] | None = None,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
    strict_polyglot: bool = True,
    preloaded_parts: dict[str, bytes] | None = None,
    preloaded_infos: list[zipfile.ZipInfo] | None = None,
    preloaded_comment: bytes = b"",
) -> str | None:
    """Recursively scan all decompressed entries of any ZIP/OOXML archive (including EOCD-prefixed and nested
    ZIP/gzip/bz2/xz payloads) with pre-open entry bounds (H-4), stored/deflate-only methods (H-5), strict layout
    verification (M-5), and UTF-16/UTF-32/entity DLP checks.

    When ``preloaded_parts`` is supplied (already validated and decompressed via ``iter_verified_zip_chunks`` by
    ``verify_office_output_invariants``), skips re-opening and re-decompressing the outer ZIP while running every
    outer, comment, extra-field, filename, raw, nested-archive, and decoded-view DLP check on the exact same bytes.
    """
    _check_server_abort(deadline, cancel_event)
    if _depth > MAX_ZIP_SCAN_DEPTH:
        return "export refused: deliverable archive nesting exceeds limit"
    if preloaded_parts is not None:
        outer_blocked = _scan_export_normalized(
            archive, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
        )
        if outer_blocked:
            return outer_blocked
        if preloaded_comment:
            blocked_ac = _scan_export_normalized(
                preloaded_comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
            ) or _scan_bytes_decoded_views(
                preloaded_comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
            )
            if blocked_ac:
                return blocked_ac
        budget = _budget if _budget is not None else [max_entries, max_total_bytes]
        entries_iter = (
            [(info.filename, preloaded_parts[info.filename], info) for info in preloaded_infos]
            if preloaded_infos is not None
            else [(name, raw, None) for name, raw in preloaded_parts.items()]
        )
        try:
            for name, raw, info in entries_iter:
                _check_server_abort(deadline, cancel_event)
                budget[0] -= 1
                if budget[0] < 0:
                    return "export refused: deliverable archive contains too many entries"
                blocked_name = _scan_export_normalized(
                    name.encode("utf-8", errors="ignore"),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked_name:
                    return blocked_name
                if info is not None:
                    if info.comment:
                        blocked_ic = _scan_export_normalized(
                            info.comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                        ) or _scan_bytes_decoded_views(
                            info.comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                        )
                        if blocked_ic:
                            return blocked_ic
                    if info.extra:
                        blocked_ie = _scan_export_normalized(
                            info.extra, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                        ) or _scan_bytes_decoded_views(
                            info.extra, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                        )
                        if blocked_ie:
                            return blocked_ie
                if len(raw) > max_entry_bytes or len(raw) > budget[1]:
                    return "export refused: deliverable exceeds decompressed size limit"
                budget[1] -= len(raw)
                blocked_raw = _scan_export(raw, extra_regex=extra_regex)
                if blocked_raw:
                    return blocked_raw
                blocked_views = _scan_bytes_decoded_views(
                    raw, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                )
                if blocked_views:
                    return blocked_views
                first_chunk = raw[:512]
                is_nested_archive = (
                    first_chunk[:4] == b"PK\x03\x04"
                    or _is_compressed_or_tar_bytes(first_chunk)
                    or _ZIP_EOCD_SIG in raw[-_ZIP_TAIL_SCAN_BYTES:]
                )
                if is_nested_archive:
                    if len(raw) > _EXPORT_MAX_NESTED_BYTES:
                        return "export refused: nested archive entry exceeds size limit"
                    nested_blocked = _scan_payload(
                        raw,
                        extra_regex=extra_regex,
                        _depth=_depth + 1,
                        _budget=budget,
                        max_entries=max_entries,
                        max_entry_bytes=max_entry_bytes,
                        max_total_bytes=max_total_bytes,
                        max_ratio=max_ratio,
                        deadline=deadline,
                        cancel_event=cancel_event,
                        strict_polyglot=strict_polyglot,
                    )
                    if nested_blocked:
                        return nested_blocked
                    continue
        except TimeoutError as exc:
            return f"export refused: {exc}"
        return None

    # H-4: Bound ZIP central-directory entry count BEFORE `zipfile.ZipFile` allocates any `ZipInfo` objects!
    try:
        eocd = validate_zip_pre_open(archive, max_entries=max_entries)
    except ValueError as exc:
        return f"export refused: {exc}"
    # Issue 1: Scan outer archive bytes (prefix before local header, archive comment, trailing bytes) as well!
    outer_blocked = _scan_export_normalized(
        archive, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
    )
    if outer_blocked:
        return outer_blocked
    budget = _budget if _budget is not None else [max_entries, max_total_bytes]
    try:
        with zipfile.ZipFile(io.BytesIO(archive), mode="r") as zf:
            if zf.comment:
                blocked_c = _scan_export_normalized(
                    zf.comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                ) or _scan_bytes_decoded_views(
                    zf.comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                )
                if blocked_c:
                    return blocked_c
            infos = zf.infolist()
            for info in infos:
                _check_server_abort(deadline, cancel_event)
                budget[0] -= 1
                if budget[0] < 0:
                    return "export refused: deliverable archive contains too many entries"
                # H-5: Reject bz2/LZMA ZIP entries whose per-read output Python's zipfile does not bound!
                if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                    return f"export refused: unsupported ZIP compression method ({info.compress_type})"
                blocked_name = _scan_export_normalized(
                    info.filename.encode("utf-8", errors="ignore"),
                    extra_regex=extra_regex,
                    deadline=deadline,
                    cancel_event=cancel_event,
                )
                if blocked_name:
                    return blocked_name
                if info.comment:
                    blocked_ic = _scan_export_normalized(
                        info.comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                    ) or _scan_bytes_decoded_views(
                        info.comment, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                    )
                    if blocked_ic:
                        return blocked_ic
                if info.extra:
                    blocked_ie = _scan_export_normalized(
                        info.extra, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                    ) or _scan_bytes_decoded_views(
                        info.extra, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
                    )
                    if blocked_ie:
                        return blocked_ie
                if info.file_size > max_entry_bytes:
                    return "export refused: deliverable entry exceeds size limit"
                if (
                    info.file_size > 1_000_000
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > max_ratio
                ):
                    return "export refused: deliverable archive exceeds compression ratio limit"
                cap = min(max_entry_bytes, budget[1])
                if cap < 0:
                    return "export refused: deliverable exceeds decompressed size limit"
                # M-2: Stream-decompress directly from `archive` (NOT `zf.open` which silently truncates at `info.file_size`!)
                # so credentials hidden past a forged/truncated `file_size` are ALWAYS scanned AND rejected!
                entry_read = 0
                raw_carry = b""
                first_chunk = b""
                tail_buf = ZipTailBuffer()
                has_xml_or_ent = False
                has_nul = False
                has_double_nul = False
                try:
                    for chunk in iter_verified_zip_chunks(
                        archive,
                        info,
                        chunk_size=_SCAN_CHUNK_BYTES,
                        max_entry_bytes=max_entry_bytes,
                        max_total_remaining=budget[1],
                        deadline=deadline,
                        cancel_event=cancel_event,
                    ):
                        entry_read += len(chunk)
                        if not first_chunk:
                            first_chunk = chunk[:512]
                        if not has_xml_or_ent and (b"&" in chunk or b"<" in chunk):
                            has_xml_or_ent = True
                        if not has_nul and b"\x00" in chunk:
                            has_nul = True
                        if not has_double_nul and (
                            b"\x00\x00" in chunk or (raw_carry.endswith(b"\x00") and chunk.startswith(b"\x00"))
                        ):
                            has_double_nul = True
                        blocked = _scan_export(raw_carry + chunk, extra_regex=extra_regex)
                        if blocked:
                            return blocked
                        raw_carry = chunk[-_SCAN_OVERLAP_BYTES:]
                        tail_buf.push(chunk)
                except ValueError as exc:
                    return f"export refused: {exc}"
                budget[1] -= entry_read

                is_nested_archive = (
                    first_chunk[:4] == b"PK\x03\x04"
                    or _is_compressed_or_tar_bytes(first_chunk)
                    or tail_buf.has_eocd()
                )
                if is_nested_archive:
                    if entry_read > _EXPORT_MAX_NESTED_BYTES:
                        return "export refused: nested archive entry exceeds size limit"
                    with zf.open(info, "r") as mf2:
                        nested_data = mf2.read(entry_read)
                    nested_blocked = _scan_payload(
                        nested_data,
                        extra_regex=extra_regex,
                        _depth=_depth + 1,
                        _budget=budget,
                        max_entries=max_entries,
                        max_entry_bytes=max_entry_bytes,
                        max_total_bytes=max_total_bytes,
                        max_ratio=max_ratio,
                        deadline=deadline,
                        cancel_event=cancel_event,
                        strict_polyglot=strict_polyglot,
                    )
                    del nested_data
                    if nested_blocked:
                        return nested_blocked
                    continue

                # Stream entity/XML-tag/UTF-16/UTF-32 scans directly from `zf.open` (zero full-entry allocation!).
                def _iter_entry_decoded(enc: str, *, byte_offset: int = 0, _info: zipfile.ZipInfo = info):
                    align = 4 if enc.lower().startswith("utf-32") else (2 if enc.lower().startswith("utf-16") else 1)
                    leftover = b""
                    with zf.open(_info, "r") as mf_dec:
                        if byte_offset:
                            mf_dec.read(byte_offset)
                        while True:
                            _check_server_abort(deadline, cancel_event)
                            raw_c = mf_dec.read(_SCAN_CHUNK_BYTES)
                            if not raw_c:
                                break
                            buf = leftover + raw_c
                            if align > 1:
                                rem = len(buf) % align
                                if rem:
                                    leftover = buf[-rem:]
                                    buf = buf[:-rem]
                                else:
                                    leftover = b""
                            if buf:
                                yield buf.decode(enc, errors="ignore")

                # L-4: Check 4-byte UTF-32 BOM BEFORE 2-byte UTF-16 BOM!
                if first_chunk[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
                    bom_enc = "utf-32-le" if first_chunk[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
                    blocked = _scan_text_stream_xml_stripped(
                        _iter_entry_decoded(bom_enc, byte_offset=4),
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if blocked:
                        return blocked
                    continue
                if first_chunk[:2] in (b"\xff\xfe", b"\xfe\xff"):
                    bom_enc = "utf-16-le" if first_chunk[:2] == b"\xff\xfe" else "utf-16-be"
                    blocked = _scan_text_stream_xml_stripped(
                        _iter_entry_decoded(bom_enc, byte_offset=2),
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if blocked:
                        return blocked
                    continue
                m_enc = _XML_ENC_RE.search(first_chunk[:256])
                if m_enc:
                    enc_name = m_enc.group(1).decode("ascii", errors="ignore")
                    if enc_name and enc_name.lower() not in ("utf-8", "utf8", "ascii") and _is_safe_text_encoding(enc_name):
                        try:
                            blocked = _scan_text_stream_xml_stripped(
                                _iter_entry_decoded(enc_name),
                                extra_regex=extra_regex,
                                deadline=deadline,
                                cancel_event=cancel_event,
                            )
                            if blocked:
                                return blocked
                        except (LookupError, UnicodeError, TypeError, ValueError):
                            pass
                if has_xml_or_ent:
                    blocked = _scan_text_stream_xml_stripped(
                        _iter_entry_decoded("utf-8"),
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    if blocked:
                        return blocked
                if has_nul:
                    for offset in (0, 1):
                        for enc in ("utf-16-le", "utf-16-be"):
                            blocked = _scan_text_stream_xml_stripped(
                                _iter_entry_decoded(enc, byte_offset=offset),
                                extra_regex=extra_regex,
                                deadline=deadline,
                                cancel_event=cancel_event,
                            )
                            if blocked:
                                return blocked
                    if has_double_nul:
                        for offset in (0, 1, 2, 3):
                            for enc in ("utf-32-le", "utf-32-be"):
                                blocked = _scan_text_stream_xml_stripped(
                                    _iter_entry_decoded(enc, byte_offset=offset),
                                    extra_regex=extra_regex,
                                    deadline=deadline,
                                    cancel_event=cancel_event,
                                )
                                if blocked:
                                    return blocked
            # M-5: After DLP checks (so credential leaks in prefixed ZIPs still report "credential"), reject ambiguous
            # polyglot ZIP layouts (`creds.zip + clean.zip`, comment-embedded clean ZIPs, missing CD entries)!
            if strict_polyglot:
                try:
                    validate_zip_strict_layout(archive, infos, eocd=eocd)
                except ValueError as exc:
                    return f"export refused: {exc}"
    except TimeoutError as exc:
        return f"export refused: {exc}"
    except (zipfile.BadZipFile, zlib.error, EOFError, OSError, RuntimeError, NotImplementedError):
        return "export refused: unreadable deliverable archive"
    return None


_ALLOWED_WORKER_META_KEYS = frozenset(
    {
        "family",
        "processor",
        "sheet_names",
        "calculation",
        "operations_applied",
        "neutralized_formulas",
        "block_count",
        "comment_count",
        "revision_count",
        "slide_count",
        "parser_version",
        "document_id",
        "theme_applied",
        "template_used",
        "layouts_used",
        "pack_icons_used",
        "qa",
        "warnings",
    }
)


def _sanitize_qa_report(raw: Any) -> dict[str, Any] | None:
    """Strictly whitelist & clamp geometric/visual QA output returned from the isolated worker."""
    if not isinstance(raw, dict):
        return None

    def _clamp_int(val: Any, lo: int, hi: int, default: int) -> int:
        if isinstance(val, bool) or not isinstance(val, (int, float)):
            return default
        if isinstance(val, float) and not math.isfinite(val):
            return default
        return max(lo, min(hi, int(val)))

    issues_out: list[dict[str, Any]] = []
    for iss in (raw.get("issues") or [])[:25]:
        if not isinstance(iss, dict):
            continue
        sev = str(iss.get("severity") or "medium").lower()
        if sev not in ("high", "medium", "low"):
            sev = "medium"
        issues_out.append(
            {
                "slide_index": _clamp_int(iss.get("slide_index"), 0, 10_000, 0),
                "severity": sev,
                "code": str(iss.get("code") or "layout")[:40],
                "shape": str(iss.get("shape") or "")[:64],
                "detail": str(iss.get("detail") or "")[:220],
            }
        )
    out_qa: dict[str, Any] = {
        "score": _clamp_int(raw.get("score"), 0, 100, 100),
        "passed": bool(raw.get("passed", True)),
        "slide_count": _clamp_int(raw.get("slide_count"), 0, 10_000, 0),
        "issue_count": _clamp_int(raw.get("issue_count"), 0, 10_000, len(issues_out)),
        "high_count": _clamp_int(raw.get("high_count"), 0, 10_000, 0),
        "medium_count": _clamp_int(raw.get("medium_count"), 0, 10_000, 0),
        "issues": issues_out,
    }
    if isinstance(raw.get("audited_slides"), list):
        out_qa["audited_slides"] = [
            _clamp_int(i, 0, 10_000, 0)
            for i in raw["audited_slides"][:80]
            if isinstance(i, int) and not isinstance(i, bool) and i >= 0
        ]
    if raw.get("skipped") is True:
        out_qa["skipped"] = True
    return out_qa


def _whitelist_worker_meta(meta_info: Any) -> dict[str, Any]:
    """Whitelist & clamp safe worker metadata keys so an executor or template-controlled string can NEVER
    overwrite server-authoritative fields or bloat tool responses (N6, Issue 3)."""
    if not isinstance(meta_info, dict):
        return {}
    out: dict[str, Any] = {}
    for k, v in meta_info.items():
        if k not in _ALLOWED_WORKER_META_KEYS:
            continue
        if k in ("family", "processor", "parser_version", "document_id"):
            out[k] = str(v)[:120] if v is not None else None
        elif k == "theme_applied":
            out[k] = str(v)[:64] if v is not None else None
        elif k == "template_used":
            out[k] = bool(v)
        elif k == "layouts_used":
            out[k] = [str(x)[:80] for x in v[:40]] if isinstance(v, list) else []
        elif k == "pack_icons_used":
            out[k] = [str(x)[:64] for x in v[:40]] if isinstance(v, list) else []
        elif k == "qa":
            qa_clean = _sanitize_qa_report(v)
            if qa_clean is not None:
                out[k] = qa_clean
        elif k == "warnings":
            out[k] = [str(x)[:300] for x in v[:50]] if isinstance(v, list) else []
        elif k == "sheet_names":
            out[k] = [str(x)[:64] for x in v[:100]] if isinstance(v, list) else []
        elif k in ("block_count", "comment_count", "revision_count", "slide_count"):
            out[k] = int(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
        else:
            out[k] = v
    return out


_ALLOWED_INSPECT_KEYS = frozenset(
    {
        "family",
        "format",
        "processor",
        "parser_version",
        "document_id",
        "source",
        "block_count",
        "blocks",
        "comments",
        "revisions",
        "slide_count",
        "slides",
        "template_info",
        "sheet_names",
        "named_ranges",
        "calculation",
        "formula_errors",
        "sheets",
        "warnings",
        "file_custom_properties",
        "exported_html",
        "content",
        "total_chars",
        "truncated",
    }
)


def _cap_server_inspect_payload(obj: Any) -> dict[str, Any]:
    """Server-side strict whitelist & hard total-size enforcement on untrusted executor inspect/export payloads
    (M7, Issue 5): guarantees output ALWAYS fits within `MAX_INSPECT_JSON_BYTES` even against a hostile worker."""
    if not isinstance(obj, dict):
        return {"truncated": True}
    clipped = {k: v for k, v in obj.items() if k in _ALLOWED_INSPECT_KEYS}
    if len(json.dumps(clipped, default=str)) <= MAX_INSPECT_JSON_BYTES:
        return clipped
    clipped["truncated"] = True
    if isinstance(clipped.get("exported_html"), str):
        clipped["exported_html"] = ""
    if isinstance(clipped.get("content"), str):
        clipped["content"] = clipped["content"][: max(0, MAX_INSPECT_JSON_BYTES - 1024)]
    if isinstance(clipped.get("file_custom_properties"), dict) and len(json.dumps(clipped["file_custom_properties"], default=str)) > 4_000:
        clipped["file_custom_properties"] = {}
    # Trim slide/block lists while keeping at least 1 populated item so slides are never starved (M6, N2)
    for key in ("slides", "blocks", "sheets", "comments", "revisions", "warnings"):
        lst = clipped.get(key)
        if isinstance(lst, list):
            lst = list(lst)
            clipped[key] = lst
            min_len = 1 if len(lst) > 0 else 0
            while len(lst) > min_len and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
                lst.pop()
    if isinstance(clipped.get("template_info"), dict) and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
        ti = dict(clipped["template_info"])
        ti.pop("sample_slides", None)
        clipped["template_info"] = ti
        if isinstance(ti.get("layouts"), list) and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
            lays = list(ti["layouts"])
            ti["layouts"] = lays
            while len(lays) > 8 and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
                lays.pop()
        if len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
            clipped["template_info"] = {
                "slide_size": ti.get("slide_size"),
                "is_template": ti.get("is_template"),
                "styling_mode": ti.get("styling_mode"),
                "layout_count": ti.get("layout_count"),
                "theme": ti.get("theme"),
            }
        if len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
            clipped.pop("template_info", None)
    # Hard final fallback: if a single oversized block/field still exceeds budget, return a tiny bounded summary!
    if len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
        fam = clipped.get("family")
        proc = clipped.get("processor")
        return {
            "family": fam[:64] if isinstance(fam, str) else None,
            "processor": proc[:64] if isinstance(proc, str) else None,
            "truncated": True,
        }
    return clipped


def _verify_and_scan_office_output(
    data: bytes,
    *,
    original_bytes: bytes | None = None,
    fmt: str | None = None,
    expected_provenance: DeliverableProvenance | None = None,
    extra_regex: str = "",
) -> str | None:
    """Verify OOXML output invariants AND run full ZIP/XML/comment/extra DLP scanning with ONE ZipFile open."""
    verified = verify_office_output_invariants(
        data,
        original_bytes=original_bytes,
        fmt=fmt,
        expected_provenance=expected_provenance,
        return_parts=True,
    )
    assert verified is not None
    parts, infos, archive_comment = verified
    return _scan_zip_xml(
        data,
        extra_regex=extra_regex,
        preloaded_parts=parts,
        preloaded_infos=infos,
        preloaded_comment=archive_comment,
    )


def _cmd_digest(command: str) -> str:
    return "sha256:" + hashlib.sha256(command.encode()).hexdigest()[:16]


def _name(path: str, name: str | None) -> str:
    base = name or posixpath.basename(path) or "output"
    return re.sub(r"[^A-Za-z0-9._-]", "_", base)[:120]


def create(
    core: CoreClient | None = None,
    backend: Backend | None = None,
    store: SandboxStore | None = None,
    artifacts: ArtifactStore | None = None,
    snapshots: SnapshotStore | None = None,
    limits: Limits | None = None,
    jwks: dict | None = None,
):
    core = core or CoreClient(SERVER)
    backend = backend or backend_from_env()
    store = store or SandboxStore()
    artifacts = artifacts or ArtifactStore()
    snapshots = snapshots or SnapshotStore()
    sessions = SessionManager(core, backend, store, snapshots, limits=limits)
    guard = Guard(SERVER, core)
    export_audit_sem = asyncio.Semaphore(max(1, int(os.environ.get("CONCLAVE_EXPORT_AUDIT_CONCURRENCY", "1"))))
    server = build_server(
        SERVER,
        "A persistent Linux sandbox with Python for this conversation (chat or room thread). Variables, imports, "
        "and files survive between steps and across follow-up questions; working files are saved incrementally after "
        "every mutating step and during long steps so they restore automatically if the sandbox stops, crashes, or is "
        "evicted. No network and no credentials. Load data with load_data(artifact_id), run code with python or exec, "
        "start fresh with reset, and hand results back with export. Everything that comes out carries the labels of "
        "everything that ever entered the session.",
        jwks=jwks,
        ready=lambda: connect_sync(store.url).close(),
    )
    server._sessions = sessions

    async def out(
        call: Call,
        held: SessionLease,
        labels: list[int],
        payload: dict,
        artifact_ids: list[str] | None = None,
        *,
        object_ref: str = "derived",
        evidence: dict[str, Any] | None = None,
        notice: str | None = None,
        save: SaveReport | None = None,
    ) -> CallToolResult:
        note = held.notice if notice is None else notice
        body: dict[str, Any] = {"session_id": held.session_id, "sandbox_id": held.sandbox_id, **payload}
        if note:
            body["notice"] = note
        if save is not None:
            body.update(save.as_payload())
        # Avoid a duplicate core.record_reads RPC when sync_reads() already confirmed every label for this
        # task tree AND there is no tool-specific object_ref or citation evidence to record.
        synced = getattr(held, "synced_labels", None)
        if (
            evidence is None
            and object_ref == "derived"
            and synced is not None
            and set(labels) <= synced
        ):
            meta = ToolResultMeta(
                label_ids=sorted(set(labels)),
                server=SERVER,
                epoch=call.claims.epoch,
                task_id=call.claims.task_id,
                artifact_ids=artifact_ids or [],
            )
            return CallToolResult(
                content=[TextContent(type="text", text=json.dumps({"items": [body]}, default=str))],
                _meta={CONCLAVE_META_KEY: meta.model_dump()},
            )
        return await labeled_result(
            call,
            core,
            SERVER,
            [],
            extra_label_ids=labels,
            artifact_ids=artifact_ids,
            payload=[body],
            extra_object_ref=object_ref,
            extra_evidence=evidence,
        )

    async def labeled_error(
        call: Call,
        labels: list[int],
        message: str,
        *,
        object_ref: str = "office:error",
    ) -> CallToolResult:
        """Record labels on core and return an error carrying `_meta.conclave` labels so failures never leak
        document structure unlabeled (M1)."""
        unique_labels = sorted(set(labels))
        if unique_labels:
            await core.record_reads(
                call.claims.task_id,
                SERVER,
                [{"label_id": lid, "object_ref": object_ref} for lid in unique_labels],
            )
        meta = ToolResultMeta(
            label_ids=unique_labels,
            server=SERVER,
            epoch=call.claims.epoch,
            task_id=call.claims.task_id,
        )
        return CallToolResult(
            content=[TextContent(type="text", text=message)],
            isError=True,
            _meta={CONCLAVE_META_KEY: meta.model_dump()},
        )

    def _redact_evidence_text(raw_s: str, limit: int, extra_rx: str) -> str:
        snippet = raw_s[:limit]
        if not snippet:
            return ""
        if _scan_export_normalized(snippet.encode("utf-8", errors="replace"), extra_regex=extra_rx):
            return "[REDACTED: blocked by credential or export deny policy]"
        return snippet

    async def loadable(call: Call, artifact_id: str) -> dict | None:
        """An artifact can go in only if it belongs to this space, meets private-room epoch bounds, and is readable."""
        try:
            art = await core.artifact(artifact_id, task_id=call.claims.task_id)
        except Exception:  # noqa: BLE001 - missing and forbidden look the same
            return None
        if art["space_id"] != call.claims.space or not set(art["label_ids"]) <= set(call.permitted):
            return None
        return art

    @server.tool(
        name="acquire",
        description="Start (or return) this conversation's sandbox session. Optionally restore a snapshot artifact.",
    )
    async def acquire(template: str = "python", restore_artifact_id: str | None = None) -> CallToolResult:
        try:
            call = await guard.check("acquire")
        except PermissionError as exc:
            return refused(exc)
        if template not in TEMPLATES:
            return text_result(f"unknown template; choose one of {sorted(TEMPLATES)}", is_error=True)
        try:
            async with sessions.use(call, "acquire", template=template) as held:
                save_report: SaveReport | None = None
                if restore_artifact_id:
                    art = await loadable(call, restore_artifact_id)
                    if not art:
                        return text_result("that artifact isn't available here", is_error=True)
                    data = await artifacts.get(art["uri"])
                    await sessions.taint(call, held, art["label_ids"])
                    await sessions.record_input(
                        held, restore_artifact_id, str(art["name"]), ".conclave/restore.tgz", list(art["label_ids"])
                    )
                    await backend.put_file(held.handle, ".conclave/restore.tgz", data)
                    r = await backend.extract_tar(held.handle, ".conclave/restore.tgz")
                    if r.exit_code != 0:
                        return text_result(f"restore failed: {r.stderr[:300]}", is_error=True)
                    save_report = await sessions.save_workspace(held, interim=False)
                labels = await sessions.sync_reads(call, held)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "acquire",
                    {"template": template, "restore": restore_artifact_id},
                    root_task_id=call.claims.root_task,
                )
                acq_payload: dict[str, Any] = {
                    "template": held.sandbox["template"],
                    "backend": held.sandbox["backend"],
                    "state": held.session["state"],
                    "cells": int(held.session.get("cells") or 0),
                    "variables": list(held.session.get("variables") or []),
                    "save_state": str(held.session.get("save_state") or "none"),
                    "save_seq": int(held.session.get("save_seq") or 0),
                }
                if held.session.get("unsaved_files"):
                    acq_payload["unsaved_files"] = list(held.session["unsaved_files"])
                return await out(call, held, labels, acq_payload, save=save_report)
        except PermissionError as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(name="load_data", description="Copy an artifact, such as an uploaded room file or a data export, into the sandbox to work on it in Python (default path: data/<name>).")
    async def load_data(artifact_id: str, path: str | None = None) -> CallToolResult:
        try:
            call = await guard.check("load_data")
            async with sessions.use(call, "load_data") as held:
                art = await loadable(call, artifact_id)
                if not art:
                    return text_result("that artifact isn't available here", is_error=True)
                dest = safe_user_path(path or f"data/{art['name']}")
                uri = str(art.get("uri") or "")
                if (not uri or uri.startswith("inline://")) and art.get("inline_content") is not None:
                    data = str(art["inline_content"]).encode("utf-8")
                else:
                    data = await artifacts.get(uri)
                # Record labels and input BEFORE placing bytes in the sandbox.
                await sessions.taint(call, held, art["label_ids"])
                await sessions.record_input(held, artifact_id, str(art["name"]), dest, list(art["label_ids"]))
                await backend.put_file(held.handle, dest, data)
                save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
                labels = await sessions.sync_reads(call, held)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "load_data",
                    {"artifact_id": artifact_id, "path": dest, "bytes": len(data), "save_state": save_report.state},
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    call, held, labels, {"path": dest, "bytes": len(data), "kind": art["kind"]}, save=save_report
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="seed_from_parent",
        description=(
            "For a subagent: copy named files from your lead's working folder into your own, at the same paths, as they "
            "were last saved. You work in a sandbox of your own and don't see your lead's files or variables otherwise. "
            f"Up to {MAX_SEED_PATHS} files at once. Your copies are yours to change; your lead's stay as they are."
        ),
    )
    async def seed_from_parent(paths: list[str]) -> CallToolResult:
        try:
            call = await guard.check("seed_from_parent")
            async with sessions.use(call, "seed_from_parent") as held:
                got = await sessions.seed_from_parent(call, held, paths)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "seed_from_parent",
                    {"paths": [f["path"] for f in got["files"]], "save_state": got["save"].state},
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    call, held, got["labels"], {"files": got["files"], "seed_seq": got["seed_seq"]}, save=got["save"]
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except (SessionBusy, FileNotFoundError, ValueError, RuntimeError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="copy_from_subagent",
        description=(
            "For a lead: copy named files out of a subagent's working folder into your own, as they were last saved. "
            "`subagent` is the id in the status of its `delegate` result, and works until your answer is finished, also "
            f"for a subagent that ran out of turns. Up to {MAX_SEED_PATHS} files at once, placed under `into`."
        ),
    )
    async def copy_from_subagent(subagent: str, paths: list[str], into: str = "from_subagent") -> CallToolResult:
        try:
            call = await guard.check("copy_from_subagent")
            async with sessions.use(call, "copy_from_subagent") as held:
                got = await sessions.copy_from_subagent(call, held, subagent.strip(), paths, into)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "copy_from_subagent",
                    {"subagent": subagent, "paths": [f["path"] for f in got["files"]], "save_state": got["save"].state},
                    root_task_id=call.claims.root_task,
                )
                return await out(call, held, got["labels"], {"files": got["files"]}, save=got["save"])
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except (SessionBusy, FileNotFoundError, ValueError, RuntimeError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="exec",
        description="Run a shell command in the work folder. background=true starts it and returns a job_id for job_status.",
    )
    async def exec_(command: str, timeout: int = 120, background: bool = False) -> CallToolResult:
        try:
            call = await guard.check("exec")
            async with sessions.use(call, "exec") as held:
                await sessions.taint(call, held)
                timeout = max(1, min(timeout, MAX_TIMEOUT))
                t0 = time.monotonic()
                if background:
                    job_id = f"job_{uuid.uuid4().hex[:10]}"
                    await backend.start_job(held.handle, job_id, command)
                    await store.set_jobs(held.session_id, True)
                    save_report = await sessions.save_workspace(held, interim=True)
                    labels = await sessions.sync_reads(call, held)
                    await store.event(
                        held.sandbox_id,
                        held.session_id,
                        call.claims.task_id,
                        "exec",
                        {"command_sha256": _cmd_digest(command), "command_bytes": len(command), "job_id": job_id},
                        root_task_id=call.claims.root_task,
                    )
                    return await out(call, held, labels, {"job_id": job_id, "state": "running"}, save=save_report)
                r, save_report = await sessions.run_with_periodic_save(
                    held, backend.run_command(held.handle, command, timeout)
                )
                labels = await sessions.sync_reads(call, held)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "exec",
                    {
                        "command_sha256": _cmd_digest(command),
                        "command_bytes": len(command),
                        "exit_code": r.exit_code,
                        "seconds": round(time.monotonic() - t0, 2),
                        "save_state": save_report.state,
                    },
                    root_task_id=call.claims.root_task,
                )
                return await out(call, held, labels, r.clipped(), save=save_report)
        except PermissionError as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="python",
        description=(
            "Run Python code in this conversation's persistent Python session. Variables, imports, and data frames "
            "survive between steps and follow-up questions; files stay in the work folder. Installed libraries: "
            "pandas, numpy, pyarrow, duckdb, matplotlib, scipy, statsmodels, numpy_financial, QuantLib, pypdf, "
            "pdfplumber, reportlab, openpyxl, lxml, Extend-HQ Office processors, and pre-installed `conclave_helpers` "
            "(available inside `python` cells via `import conclave_helpers as ch`: `ch.inspect_files()`, `ch.load_table(path)`, "
            "`ch.ExcelReport`, `ch.write_excel(...)`, `ch.save_bar`, `ch.save_line`, `ch.save_waterfall(path, labels, values, totals=[0, -1])` "
            "(`totals`: the bars that are totals and not changes, `[]` if none), `ch.save_fig`). "
            "Prefer 2-3 cohesive scripts using `conclave_helpers` over many small serial cells or hand-coded styling boilerplate."
        ),
    )
    async def python(code: str, timeout: int = 120) -> CallToolResult:
        try:
            call = await guard.check("python")
            async with sessions.use(call, "python", kind="run") as held:
                await sessions.taint(call, held)
                cell_ts = f"{int(time.time() * 1000)}_{uuid.uuid4().hex[:6]}"
                cell = f".conclave/cells/{cell_ts}.py"
                cell_ref = f"cell-{cell_ts}"
                res = await sessions.run_python(
                    call, held, cell, cell_ref, code, max(1, min(timeout, MAX_TIMEOUT))
                )
                save_report: SaveReport | None = res.get("save")
                labels = await sessions.sync_reads(call, held)
                py_ev_detail: dict[str, Any] = {
                    "cell": cell,
                    "lines": code.count("\n") + 1,
                    "exit_code": res["exit_code"],
                    "seconds": res["seconds"],
                    "died": res["died"],
                }
                if save_report is not None:
                    py_ev_detail["save_state"] = save_report.state
                    if save_report.unsaved:
                        py_ev_detail["unsaved_files"] = save_report.unsaved[:10]
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "python",
                    py_ev_detail,
                    root_task_id=call.claims.root_task,
                )
                # Gather session inputs + current work files so Click-to-Verify Citation Drawer displays them.
                # Derive workspace files directly from the already-computed save_workspace manifest to avoid a
                # redundant backend.list_files() exec on every python call.
                inputs: list[str] = []
                seen_inputs: set[str] = set()
                with contextlib.suppress(Exception):
                    for inp in await sessions.session_inputs(held.session_id):
                        p = str(inp.get("path") or inp.get("name") or "")
                        if p and not p.startswith(".conclave/") and p not in seen_inputs:
                            seen_inputs.add(p)
                            inputs.append(p)
                if save_report is not None and save_report.manifest_paths is not None:
                    # Keep ev["inputs"] consistent with list_files (depth <= 3, top-level files first, sorted).
                    ordered_paths = sorted(
                        (p for p in save_report.manifest_paths if p and not p.startswith(".conclave/") and p.count("/") <= 3),
                        key=lambda p: (p.count("/"), p),
                    )
                    for p in ordered_paths:
                        if p not in seen_inputs:
                            seen_inputs.add(p)
                            inputs.append(p)
                else:
                    with contextlib.suppress(Exception):
                        raw_files = await backend.list_files(held.handle, ".")
                        for item in raw_files:
                            p = item.get("path") if isinstance(item, dict) else str(item)
                            if p and not p.startswith(".conclave/") and p not in seen_inputs:
                                seen_inputs.add(p)
                                inputs.append(p)
                inputs = inputs[:20]

                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                ev_stdout = res["stdout"]
                if res["result"]:
                    ev_stdout = f"{ev_stdout.rstrip()}\n=> {res['result']}" if ev_stdout.strip() else res["result"]
                ev = {
                    "kind": "sandbox_cell",
                    "title": f"Python cell ({cell_ref})",
                    "cell": cell,
                    "session_id": held.session_id,
                    "code": _redact_evidence_text(code, 8000, extra_rx),
                    "inputs": inputs,
                    "stdout": _redact_evidence_text(ev_stdout, 4000, extra_rx),
                    "stderr": _redact_evidence_text(res["stderr"], 1500, extra_rx),
                    "exit_code": res["exit_code"],
                }
                body: dict[str, Any] = {
                    "cell_ref": cell_ref,
                    "exit_code": res["exit_code"],
                    "stdout": res["stdout"],
                    "stderr": res["stderr"],
                    "timed_out": res["timed_out"],
                    "variables": res["variables"],
                    "cells": res["cells"],
                    "seconds": res["seconds"],
                }
                if res["result"]:
                    body["result"] = res["result"]
                return await out(
                    call,
                    held,
                    labels,
                    body,
                    object_ref=cell_ref,
                    evidence=ev,
                    notice=res["notice"],
                    save=save_report,
                )
        except PermissionError as exc:
            return refused(exc)
        except (SessionBusy, RuntimeError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(name="job_status", description="Check on a background shell job started with exec: its state, exit code and the end of its log.")
    async def job_status(job_id: str) -> CallToolResult:
        try:
            call = await guard.check("job_status")
            async with sessions.use(call, "job_status") as held:
                if not re.fullmatch(r"job_[0-9a-f]{10}", job_id):
                    return text_result("unknown job", is_error=True)
                status = await backend.job_status(held.handle, job_id)
                still_running = status.get("state") == "running"
                if status.get("state") == "done":
                    still_running = await backend.jobs_running(held.handle)
                    await store.set_jobs(held.session_id, still_running)
                save_report = await sessions.save_workspace(held, interim=still_running)
                labels = await sessions.sync_reads(call, held)
                return await out(call, held, labels, {"job_id": job_id, **status}, save=save_report)
        except PermissionError as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError:
            return text_result("unknown job", is_error=True)

    @server.tool(name="write_file", description="Write a text file, such as a script, CSV or markdown, in the sandbox's work folder.")
    async def write_file(path: str, content: str) -> CallToolResult:
        try:
            call = await guard.check("write_file")
            async with sessions.use(call, "write_file") as held:
                dest = safe_user_path(path)
                await sessions.taint(call, held)
                await backend.put_file(held.handle, dest, content.encode())
                save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
                labels = await sessions.sync_reads(call, held)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "write_file",
                    {"path": dest, "bytes": len(content), "save_state": save_report.state},
                    root_task_id=call.claims.root_task,
                )
                return await out(call, held, labels, {"path": dest, "bytes": len(content.encode())}, save=save_report)
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(name="read_file", description="Read a text file from the sandbox's work folder (up to 200 KB). For uploaded room files or library documents use their own tools.")
    async def read_file(path: str) -> CallToolResult:
        try:
            call = await guard.check("read_file")
            async with sessions.use(call, "read_file") as held:
                data = await backend.get_file(held.handle, safe_user_path(path), max_bytes=200_000)
                labels = await sessions.sync_reads(call, held)
                try:
                    text = data.decode()
                except UnicodeDecodeError:
                    return text_result("binary file; export it instead", is_error=True)
                return await out(call, held, labels, {"path": path, "content": text})
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(name="list_files", description="List the files in the sandbox's work folder (three levels deep), to see what is loaded or was made.")
    async def list_files(path: str = ".") -> CallToolResult:
        try:
            call = await guard.check("list_files")
            async with sessions.use(call, "list_files") as held:
                files = await backend.list_files(held.handle, safe_user_path(path))
                labels = await sessions.sync_reads(call, held)
                return await out(call, held, labels, {"files": files})
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(name="export", description="Save a file from the sandbox as an artifact the space can see. Returns its artifact id.")
    async def export(path: str, name: str | None = None) -> CallToolResult:
        try:
            call = await guard.check("export")
            async with sessions.use(call, "export") as held:
                src = safe_user_path(path)
                data = await backend.get_file(held.handle, src)
                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                fname = _name(src, name)
                ext_check = posixpath.splitext(fname.rstrip(". "))[1].lower()
                is_ooxml_ext = ext_check in _OOXML_EXPORT_EXTS
                is_tar_ext = ext_check in (".tar", ".tgz")

                def _run_export_audit(cancel_ev: threading.Event) -> str | None:
                    deadline = time.monotonic() + _EXPORT_AUDIT_TIMEOUT_SECONDS
                    try:
                        # L-5: Sniff the FULL payload, off the event loop.
                        is_archive_payload = (
                            _is_zip_bytes(data)
                            or looks_like_flat_odf_bytes(data)
                            or _is_compressed_or_tar_bytes(data)
                            or ext_check in _ARCHIVE_EXPORT_EXTS
                        )
                        # M-1: Run DLP credential scan FIRST so credentials inside `.xlsb`/`.xls` still report
                        # `"credential"`, then refuse legacy binary Office formats immediately afterward!
                        if is_ooxml_ext or is_archive_payload:
                            blk = _scan_payload(
                                data,
                                extra_regex=extra_rx,
                                max_entries=_EXPORT_MAX_ENTRIES,
                                max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
                                max_total_bytes=_EXPORT_MAX_TOTAL_BYTES,
                                max_ratio=_EXPORT_MAX_RATIO,
                                deadline=deadline,
                                cancel_event=cancel_ev,
                            )
                        else:
                            blk = _scan_payload(
                                data, extra_regex=extra_rx, deadline=deadline, cancel_event=cancel_ev
                            )
                        if blk:
                            return blk
                        if ext_check in _DISALLOWED_BINARY_EXCEL_EXTS or data.startswith(_OLE2_MAGIC):
                            return (
                                f"workbook export blocked: binary/legacy Office ({ext_check or 'OLE2'}) exports are "
                                "not supported; save and export as .xlsx/.docx/.pptx instead"
                            )
                        if is_ooxml_ext or is_archive_payload:
                            return _audit_exported_archive(
                                data,
                                is_ooxml_ext,
                                expect_tar=is_tar_ext,
                                deadline=deadline,
                                cancel_event=cancel_ev,
                            )
                        return None
                    except TimeoutError as exc:
                        return f"workbook export blocked: {exc}"

                # M-2: Hold `export_audit_sem` until the worker thread ACTUALLY finishes, even if this coroutine is
                # cancelled; signal `cancel_ev` on cancellation so the worker aborts promptly.
                await export_audit_sem.acquire()
                cancel_ev = threading.Event()
                audit_fut = asyncio.ensure_future(_run_in_fresh_thread(_run_export_audit, cancel_ev))
                audit_fut.add_done_callback(lambda _f: export_audit_sem.release())
                try:
                    audit_err = await asyncio.shield(audit_fut)
                except asyncio.CancelledError:
                    cancel_ev.set()
                    raise
                if audit_err:
                    return text_result(audit_err, is_error=True)
                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
                gated = await _check_gate(
                    call,
                    "sandbox.export",
                    {"path": src, "name": fname, "bytes": len(data), "content_sha256": content_sha256},
                    labels,
                    action_label="export",
                )
                if gated is not None:
                    return gated
                uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
                _EXT_KINDS = {
                    ".pptx": "pptx",
                    ".potx": "pptx",
                    ".docx": "docx",
                    ".xlsx": "xlsx",
                    ".pdf": "pdf",
                    ".csv": "csv",
                    ".md": "markdown",
                    ".html": "html",
                    ".svg": "svg",
                    ".png": "png",
                    ".jpg": "jpeg",
                    ".jpeg": "jpeg",
                }
                ext = posixpath.splitext(fname)[1].lower()
                kind = _EXT_KINDS.get(ext) or (mimetypes.guess_type(fname)[0] or "application/octet-stream").split("/")[-1]
                render_mode = (
                    kind
                    if kind in ("pptx", "docx", "xlsx", "pdf", "csv", "markdown", "html", "svg", "png", "jpeg")
                    else None
                )
                artifact_id = await core.create_artifact(
                    space_id=call.claims.space,
                    epoch=call.claims.epoch,
                    task_id=call.claims.task_id,
                    label_ids=labels,
                    uri=uri,
                    kind=kind,
                    name=fname,
                    size_bytes=len(data),
                    render_mode=render_mode,
                    revise_same_name=True,
                )
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "export",
                    {"path": src, "artifact_id": artifact_id, "bytes": len(data)},
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    call,
                    held,
                    labels,
                    {"artifact_id": artifact_id, "name": fname, "bytes": len(data)},
                    artifact_ids=[artifact_id],
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(name="snapshot", description="Save the whole work folder as an artifact, to restore later with acquire.")
    async def snapshot() -> CallToolResult:
        try:
            call = await guard.check("snapshot")
            async with sessions.use(call, "snapshot") as held:
                r = await backend.run(
                    held.handle,
                    "mkdir -p .conclave && rm -f .conclave/snapshot.tar .conclave/snapshot.tar.gz .conclave/snapshot.tgz "
                    "&& tar cf .conclave/snapshot.tar --exclude=./.conclave . "
                    "&& gzip -n .conclave/snapshot.tar "
                    "&& mv .conclave/snapshot.tar.gz .conclave/snapshot.tgz",
                    timeout=300,
                )
                if r.exit_code != 0:
                    return text_result(f"snapshot failed: {r.stderr[:300]}", is_error=True)
                data = await backend.get_file(held.handle, ".conclave/snapshot.tgz")
                rt_cfg = await core.runtime_config(max_age=2.0)
                # M-2 + L-4: Acquire `export_audit_sem` FIRST, start the deadline INSIDE the worker after acquiring,
                # hold the semaphore until the worker thread ACTUALLY exits, and signal `snap_cancel` on cancellation!
                def _run_snap_audit(cancel_ev: threading.Event) -> tuple[str | None, str, int]:
                    dl = time.monotonic() + _EXPORT_AUDIT_TIMEOUT_SECONDS
                    try:
                        return _inspect_tar_gz(
                            data,
                            extra_regex=str(rt_cfg.get("export_deny_regex") or ""),
                            deadline=dl,
                            cancel_event=cancel_ev,
                        )
                    except TimeoutError:
                        return "export refused: snapshot audit timed out", "", 0

                await export_audit_sem.acquire()
                snap_cancel = threading.Event()
                snap_fut = asyncio.ensure_future(_run_in_fresh_thread(_run_snap_audit, snap_cancel))
                snap_fut.add_done_callback(lambda _f: export_audit_sem.release())
                try:
                    blocked, content_sha256, content_bytes = await asyncio.shield(snap_fut)
                except asyncio.CancelledError:
                    snap_cancel.set()
                    raise
                if blocked:
                    return text_result(blocked, is_error=True)
                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                gated = await _check_gate(
                    call,
                    "sandbox.snapshot",
                    {"name": "snapshot.tgz", "bytes": content_bytes, "content_sha256": content_sha256},
                    labels,
                    action_label="snapshot",
                )
                if gated is not None:
                    return gated
                uri = await artifacts.put(call.claims.space, call.claims.epoch, "snapshot.tgz", data)
                artifact_id = await core.create_artifact(
                    space_id=call.claims.space,
                    epoch=call.claims.epoch,
                    task_id=call.claims.task_id,
                    label_ids=labels,
                    uri=uri,
                    kind="snapshot",
                    name="snapshot.tgz",
                    size_bytes=len(data),
                )
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "snapshot",
                    {"artifact_id": artifact_id, "bytes": len(data)},
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    call, held, labels, {"artifact_id": artifact_id, "bytes": len(data)}, artifact_ids=[artifact_id]
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)

    _task_created_cache: dict[str, str] = {}

    async def _task_created_iso(call: Call) -> str:
        """Fetch immutable root task creation timestamp so audit trails carry a real date while remaining
        byte-deterministic across retries and separate processes."""
        root_id = call.claims.root_task
        cached = _task_created_cache.get(root_id)
        if cached is not None:
            return cached
        if hasattr(core, "task"):
            try:
                trow = await core.task(root_id)
                raw_ts = trow.get("created_at") if isinstance(trow, dict) else None
                if raw_ts:
                    dt = datetime.fromisoformat(str(raw_ts))
                    iso = dt.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
                    if len(_task_created_cache) >= 2048:
                        _task_created_cache.clear()
                    _task_created_cache[root_id] = iso
                    return iso
            except Exception:  # noqa: BLE001, S110
                pass
        return "2026-01-01T00:00:00Z"

    _mem_source_snapshots: dict[tuple[str, str], list[str]] = {}

    async def _provenance_for(
        call: Call,
        *,
        created_iso: str,
        include_sources: bool = True,
        snapshot_key: str | None = None,
    ) -> tuple[DeliverableProvenance, list[str]]:
        cited: list[str] = []
        if include_sources and hasattr(core, "task_sources"):
            try:
                src_rows = await core.task_sources(call.claims.root_task)
                cited = sorted(
                    {
                        f"{r['server']}:{r['object_ref']}"
                        for r in src_rows
                        if r.get("object_ref")
                        and not str(r["object_ref"]).startswith(
                            ("deliverable:", "office:create:", "office:mutate:", "office:error")
                        )
                    }
                )
            except Exception:  # noqa: BLE001
                cited = []
        live_cited = cited
        embedded_cited = cited
        if include_sources and snapshot_key:
            call_digest = hashlib.sha256(snapshot_key.encode("utf-8")).hexdigest()
            if hasattr(store, "snapshot_sources"):
                try:
                    embedded_cited = await store.snapshot_sources(call.claims.root_task, call_digest, cited)
                except Exception:  # noqa: BLE001 - fallback for in-memory or pre-migration stores
                    embedded_cited = _mem_source_snapshots.setdefault((call.claims.root_task, call_digest), cited)
            else:
                embedded_cited = _mem_source_snapshots.setdefault((call.claims.root_task, call_digest), cited)
        return (
            DeliverableProvenance(
                space_id=call.claims.space,
                epoch=call.claims.epoch,
                task_id=call.claims.task_id,
                root_task_id=call.claims.root_task,
                sources=embedded_cited,
                generated_at=created_iso,
            ),
            live_cited,
        )

    def _approval_required_result(call: Call, labels: list[int], approval_id: str) -> CallToolResult:
        meta = ToolResultMeta(
            label_ids=sorted(set(labels)),
            server=SERVER,
            epoch=call.claims.epoch,
            task_id=call.claims.task_id,
            status="approval_required",
            approval_id=approval_id,
        )
        return CallToolResult(
            content=[
                TextContent(
                    type="text",
                    text=json.dumps({"status": "approval_required", "approval_id": approval_id}),
                )
            ],
            isError=False,
            _meta={CONCLAVE_META_KEY: meta.model_dump()},
        )

    async def _load_office_input(
        call: Call,
        held: SessionLease,
        path: str | None,
        artifact_id: str | None,
        *,
        taint_now: bool = True,
    ) -> tuple[bytes, str, list[int], dict | None]:
        """Read Office file bytes either from `/work/<path>` or from a permitted space `artifact_id`
        with strict input size bounds on BOTH branches (H1)."""
        if bool(path) == bool(artifact_id):
            raise ValueError("provide exactly one of path or artifact_id")
        if artifact_id:
            art = await loadable(call, artifact_id)
            if not art:
                raise FileNotFoundError("that artifact isn't available here")
            declared_size = art.get("size_bytes")
            if isinstance(declared_size, int) and declared_size > MAX_OFFICE_INPUT_BYTES:
                raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
            data = await artifacts.get(art["uri"])
            if len(data) > MAX_OFFICE_INPUT_BYTES:
                raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
            if taint_now:
                labels = await sessions.taint(call, held, art["label_ids"])
                await sessions.record_input(held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"]))
            else:
                labels = list(held.session["label_ids"])
            return data, str(art["name"]), labels, art
        src = safe_user_path(path or "")
        data = await backend.get_file(held.handle, src, max_bytes=MAX_OFFICE_INPUT_BYTES)
        if len(data) > MAX_OFFICE_INPUT_BYTES:
            raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
        labels = list(held.session["label_ids"])
        return data, src, labels, None

    class _AssetLoadError(Exception):
        """Raised when loading/validating auxiliary PPTX assets fails after reading one or more labeled artifacts (M1)."""

        def __init__(self, message: str, labels: list[int], art_inputs: list[tuple[str, dict]]) -> None:
            super().__init__(message)
            self.labels = sorted(set(labels))
            self.art_inputs = list(art_inputs)

    def _assert_uri_in_artifact_store(uri: str, kind_label: str) -> str:
        """Defense-in-depth containment check: slide pack URIs must reside inside `artifacts.base`."""
        u = str(uri or "").strip()
        parsed = urlparse(u)
        base = urlparse(artifacts.base.rstrip("/"))
        if parsed.scheme == base.scheme == "file" and not parsed.netloc:
            resolved = Path(parsed.path).resolve()
            base_resolved = Path(base.path).resolve()
            if resolved.is_relative_to(base_resolved) and resolved != base_resolved:
                return u
        elif parsed.scheme == base.scheme == "s3" and parsed.netloc == base.netloc:
            base_prefix = base.path.rstrip("/")
            if parsed.path.startswith(f"{base_prefix}/") and ".." not in parsed.path.split("/"):
                return u
        raise ValueError(f"{kind_label} URI is outside Conclave artifact storage")

    async def _load_slide_pack_blob(
        uri: str,
        *,
        max_bytes: int,
        kind_label: str,
        budget: dict[str, Any],
    ) -> tuple[bytes, str]:
        safe_uri = _assert_uri_in_artifact_store(uri, kind_label)
        cache: dict[str, tuple[bytes, str]] = budget.setdefault("pack_cache", {})
        if safe_uri in cache:
            return cache[safe_uri]
        try:
            data = await artifacts.get(safe_uri)
        except (FileNotFoundError, OSError) as exc:
            # H4: never leak host filesystem paths or raw OS error strings
            raise ValueError(f"{kind_label} is unavailable in artifact storage") from exc
        if not data:
            raise ValueError(f"{kind_label} is empty")
        if len(data) > max_bytes:
            raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
        if budget["total_bytes"] + len(data) > budget["max_total_bytes"]:
            raise ValueError(
                f"total attached assets exceed maximum aggregate size ({budget['max_total_bytes']} bytes)"
            )
        budget["total_bytes"] += len(data)
        blob_key = f"pk{len(cache)}"
        cache[safe_uri] = (data, blob_key)
        return data, blob_key

    async def _resolve_slide_pack_for_call(
        call: Call,
        *,
        ref: str | None = None,
    ) -> dict[str, Any] | None:
        resolver = getattr(core, "resolve_task_slide_pack", None)
        if resolver is None:
            return None
        try:
            pack = await resolver(call.claims.task_id, ref=ref)
        except httpx.HTTPStatusError as exc:
            if exc.response.status_code == 404:
                return None
            raise ValueError(f"corporate slide pack registry returned HTTP {exc.response.status_code}") from exc
        except httpx.HTTPError as exc:
            raise ValueError("corporate slide pack registry is temporarily unavailable") from exc
        if not pack or not isinstance(pack, dict):
            return None
        pack_labels = [int(x) for x in (pack.get("label_ids") or [])]
        if pack_labels and not (set(pack_labels) <= set(call.permitted)):
            return None
        return pack

    def _stat_local_sandbox_file(held: SessionLease, rel_path: str) -> int | None:
        """Best-effort in-process lstat size for LocalBackend paths (never follows symlinks)."""
        if getattr(backend, "name", "") != "local":
            return None
        work = held.handle.get("work") if isinstance(held.handle, dict) else None
        if not work:
            return None
        try:
            root = Path(str(work)).resolve()
            cand = root / rel_path
            if cand.is_symlink():
                return None
            st = cand.lstat()
            if not stat.S_ISREG(st.st_mode):
                return None
            if not cand.resolve().is_relative_to(root):
                return None
            return int(st.st_size)
        except OSError:
            return None

    def _stat_local_uri_file(uri: str) -> int | None:
        parsed = urlparse(uri)
        if parsed.scheme != "file" or parsed.netloc:
            return None
        try:
            st = Path(parsed.path).stat()
            return int(st.st_size) if stat.S_ISREG(st.st_mode) else None
        except OSError:
            return None

    async def _fetch_optional_asset_raw(
        call: Call,
        held: SessionLease,
        *,
        path: str | None = None,
        artifact_id: str | None = None,
        max_bytes: int = 5_000_000,
        kind_label: str = "asset",
        preloaded_art: dict | None = None,
    ) -> tuple[bytes, str, list[int], dict | None]:
        """Pure I/O fetch of an auxiliary asset without mutating shared budget state (safe for asyncio.gather)."""
        if bool(path) == bool(artifact_id):
            raise ValueError(f"{kind_label} requires exactly one of path or artifact_id")
        if path is not None and not isinstance(path, str):
            raise ValueError(f"{kind_label} path must be a string")
        if artifact_id is not None and not isinstance(artifact_id, str):
            raise ValueError(f"{kind_label} artifact_id must be a string")
        if artifact_id:
            art = preloaded_art if preloaded_art is not None else await loadable(call, artifact_id)
            if not art:
                raise FileNotFoundError(f"{kind_label} artifact isn't available here")
            declared_size = art.get("size_bytes")
            if isinstance(declared_size, int) and declared_size > max_bytes:
                raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
            data = await artifacts.get(art["uri"])
            if len(data) > max_bytes:
                raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
            return data, str(art["name"]), list(art["label_ids"]), art
        src = safe_user_path(path or "")
        data = await backend.get_file(held.handle, src, max_bytes=max_bytes)
        if len(data) > max_bytes:
            raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
        return data, src, [], None

    async def _fetch_slide_pack_blob_raw(uri: str, *, max_bytes: int, kind_label: str) -> bytes:
        """Pure I/O fetch of a slide-pack blob without mutating shared budget state (safe for asyncio.gather)."""
        safe_uri = _assert_uri_in_artifact_store(uri, kind_label)
        try:
            data = await artifacts.get(safe_uri)
        except (FileNotFoundError, OSError) as exc:
            # H4: never leak host filesystem paths or raw OS error strings
            raise ValueError(f"{kind_label} is unavailable in artifact storage") from exc
        if not data:
            raise ValueError(f"{kind_label} is empty")
        if len(data) > max_bytes:
            raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
        return data

    async def _resolve_pptx_brand_assets(
        call: Call,
        held: SessionLease,
        *,
        template_path: str | None,
        template_artifact_id: str | None,
        brand: dict[str, Any] | None,
        sections: list[dict[str, Any]] | None,
        slide_pack_rec: dict[str, Any] | None = None,
    ) -> tuple[dict[str, Any], bytes | None, list[int], list[tuple[str, dict]], list[str], list[str]]:
        """Load corporate template (or registered slide pack), brand logos, custom fonts, and per-section images
        concurrently with strict H1 caps, blob deduplication, and full incremental IFC label tracking on both
        success and error paths."""
        # Pre-check counts BEFORE reading any bytes (H1, M7)
        img_sections = [
            (idx, sec["image"])
            for idx, sec in enumerate(sections or [])
            if isinstance(sec, dict)
            and isinstance(sec.get("image"), dict)
            and (sec["image"].get("path") or sec["image"].get("artifact_id"))
        ]
        if len(img_sections) > MAX_PPTX_IMAGES:
            raise ValueError(f"at most {MAX_PPTX_IMAGES} slide images may be attached per deck")

        raw_font_paths = [
            fp.strip()
            for fp in (brand.get("font_paths") or [] if isinstance(brand, dict) else [])
            if isinstance(fp, str) and fp.strip()
        ]
        raw_font_aids = [
            fa.strip()
            for fa in (brand.get("font_artifact_ids") or [] if isinstance(brand, dict) else [])
            if isinstance(fa, str) and fa.strip()
        ]
        if len(raw_font_paths) + len(raw_font_aids) > MAX_PPTX_CUSTOM_FONTS:
            raise ValueError(f"at most {MAX_PPTX_CUSTOM_FONTS} custom fonts may be attached per deck")

        # v2 M3: Keep separate bounded budgets for the corporate slide pack (up to 9.5 MB) and caller assets
        # (up to 9.5 MB) so a legitimate large default pack doesn't silently vanish when a caller adds a slide image.
        budget: dict[str, Any] = {
            "total_bytes": 0,
            "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES,
            "cache": {},
        }
        pack_budget: dict[str, Any] = {
            "total_bytes": 0,
            "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES,
            "cache": {},
        }
        worker_extras: dict[str, Any] = {}
        asset_blobs_b64: dict[str, str] = {}
        template_bytes: bytes | None = None
        extra_labels: list[int] = []
        art_inputs: list[tuple[str, dict]] = []
        seen_art_ids: set[str] = set()
        input_names: list[str] = []
        digests: list[str] = []

        def _track_loaded(
            raw_b: bytes, name: str, lbls: list[int], art_rec: dict | None, art_id: str | None, bkey: str
        ) -> None:
            if bkey not in asset_blobs_b64:
                asset_blobs_b64[bkey] = base64.b64encode(raw_b).decode("ascii")
            extra_labels.extend(lbls)
            if art_rec and art_id and art_id not in seen_art_ids:
                seen_art_ids.add(art_id)
                art_inputs.append((art_id, art_rec))
            if name not in input_names:
                input_names.append(name)

        # Merge corporate slide pack brand defaults underneath explicit caller brand overrides
        merged_brand: dict[str, Any] = {}
        if slide_pack_rec is not None:
            if slide_pack_rec.get("brand_name"):
                merged_brand["brand_name"] = str(slide_pack_rec["brand_name"])
            if slide_pack_rec.get("footer_text"):
                merged_brand["footer_text"] = str(slide_pack_rec["footer_text"])
            if slide_pack_rec.get("logo_position"):
                merged_brand["logo_position"] = str(slide_pack_rec["logo_position"])
            if slide_pack_rec.get("logo_width_in") is not None:
                merged_brand["logo_width_in"] = float(slide_pack_rec["logo_width_in"])
        if isinstance(brand, dict):
            for k, v in brand.items():
                if k not in (
                    "logo_path",
                    "logo_artifact_id",
                    "logo_dark_path",
                    "logo_dark_artifact_id",
                    "font_paths",
                    "font_artifact_ids",
                ):
                    merged_brand[k] = v
        if merged_brand:
            worker_extras["brand"] = merged_brand

        # Build canonical slot list and deduplicated concurrent fetch plan.
        # Each slot: (role, extra_info, is_pack, fetch_key, path, art_id, pack_uri, max_bytes, kind_label)
        slots: list[dict[str, Any]] = []
        unique_fetches: dict[tuple[str, str], dict[str, Any]] = {}

        def _register_caller_slot(
            role: str,
            *,
            path: Any = None,
            artifact_id: Any = None,
            max_bytes: int,
            kind_label: str,
            meta: Any = None,
        ) -> None:
            if bool(path) == bool(artifact_id):
                raise ValueError(f"{kind_label} requires exactly one of path or artifact_id")
            if path is not None and not isinstance(path, str):
                raise ValueError(f"{kind_label} path must be a string")
            if artifact_id is not None and not isinstance(artifact_id, str):
                raise ValueError(f"{kind_label} artifact_id must be a string")
            if artifact_id:
                fkey = ("art", str(artifact_id))
            else:
                fkey = ("path", safe_user_path(path or ""))
            slots.append(
                {
                    "role": role,
                    "is_pack": False,
                    "fkey": fkey,
                    "path": fkey[1] if fkey[0] == "path" else None,
                    "art_id": fkey[1] if fkey[0] == "art" else None,
                    "max_bytes": max_bytes,
                    "kind_label": kind_label,
                    "meta": meta,
                }
            )
            prev = unique_fetches.get(fkey)
            if prev is None:
                unique_fetches[fkey] = {
                    "is_pack": False,
                    "path": fkey[1] if fkey[0] == "path" else None,
                    "art_id": fkey[1] if fkey[0] == "art" else None,
                    "max_bytes": max_bytes,
                    "kind_label": kind_label,
                }
            elif max_bytes > prev["max_bytes"]:
                prev["max_bytes"] = max_bytes

        def _register_pack_slot(
            role: str, *, uri: str, max_bytes: int, kind_label: str, display_name: str, meta: Any = None
        ) -> None:
            safe_uri = _assert_uri_in_artifact_store(uri, kind_label)
            fkey = ("pack", safe_uri)
            slots.append(
                {
                    "role": role,
                    "is_pack": True,
                    "fkey": fkey,
                    "uri": safe_uri,
                    "max_bytes": max_bytes,
                    "kind_label": kind_label,
                    "display_name": display_name,
                    "meta": meta,
                }
            )
            prev = unique_fetches.get(fkey)
            if prev is None:
                unique_fetches[fkey] = {
                    "is_pack": True,
                    "uri": safe_uri,
                    "max_bytes": max_bytes,
                    "kind_label": kind_label,
                }
            elif max_bytes > prev["max_bytes"]:
                prev["max_bytes"] = max_bytes

        if template_path or template_artifact_id:
            _register_caller_slot(
                "template",
                path=template_path,
                artifact_id=template_artifact_id,
                max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
                kind_label="PowerPoint template",
            )
        elif slide_pack_rec is not None and slide_pack_rec.get("template_uri"):
            pack_name = str(slide_pack_rec.get("template_filename") or f"{slide_pack_rec.get('slug', 'pack')}.potx")
            _register_pack_slot(
                "template",
                uri=str(slide_pack_rec["template_uri"]),
                max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
                kind_label="corporate slide pack template",
                display_name=f"slide_pack:{slide_pack_rec.get('slug')}/{pack_name}",
            )

        caller_logo = isinstance(brand, dict) and (brand.get("logo_path") or brand.get("logo_artifact_id"))
        caller_logo_dark = isinstance(brand, dict) and (brand.get("logo_dark_path") or brand.get("logo_dark_artifact_id"))
        if caller_logo:
            assert isinstance(brand, dict)
            _register_caller_slot(
                "logo",
                path=brand.get("logo_path"),
                artifact_id=brand.get("logo_artifact_id"),
                max_bytes=5_000_000,
                kind_label="brand logo",
            )
        elif slide_pack_rec is not None and slide_pack_rec.get("logo_light_uri"):
            _register_pack_slot(
                "logo",
                uri=str(slide_pack_rec["logo_light_uri"]),
                max_bytes=5_000_000,
                kind_label="slide pack light logo",
                display_name=str(slide_pack_rec.get("logo_light_filename") or "logo.png"),
            )

        if caller_logo_dark:
            assert isinstance(brand, dict)
            _register_caller_slot(
                "logo_dark",
                path=brand.get("logo_dark_path"),
                artifact_id=brand.get("logo_dark_artifact_id"),
                max_bytes=5_000_000,
                kind_label="dark brand logo",
            )
        elif slide_pack_rec is not None and slide_pack_rec.get("logo_dark_uri"):
            _register_pack_slot(
                "logo_dark",
                uri=str(slide_pack_rec["logo_dark_uri"]),
                max_bytes=5_000_000,
                kind_label="slide pack dark logo",
                display_name=str(slide_pack_rec.get("logo_dark_filename") or "logo-dark.png"),
            )

        has_caller_fonts = bool(raw_font_paths or raw_font_aids)
        for fp in raw_font_paths:
            _register_caller_slot("font", path=fp, max_bytes=4_000_000, kind_label="font")
        for fa_id in raw_font_aids:
            _register_caller_slot("font", artifact_id=fa_id, max_bytes=4_000_000, kind_label="font")
        if not has_caller_fonts and slide_pack_rec is not None and isinstance(slide_pack_rec.get("fonts"), list):
            for pf in slide_pack_rec["fonts"][:MAX_PPTX_CUSTOM_FONTS]:
                if not isinstance(pf, dict) or not pf.get("uri"):
                    continue
                _register_pack_slot(
                    "font",
                    uri=str(pf["uri"]),
                    max_bytes=4_000_000,
                    kind_label="slide pack font",
                    display_name=str(pf.get("filename") or "brand.ttf"),
                )

        for idx, img_spec in img_sections:
            _register_caller_slot(
                "slide_image",
                path=img_spec.get("path"),
                artifact_id=img_spec.get("artifact_id"),
                max_bytes=5_000_000,
                kind_label=f"slide {idx + 1} image",
                meta=idx,
            )

        # Pre-check declared artifact size_bytes and local file stat sizes against aggregate budgets BEFORE
        # downloading any blobs in parallel, and cap concurrent blob fetches to Semaphore(4) for 512Mi pods.
        fetched: dict[tuple[str, str], Any] = {}
        if unique_fetches:
            art_meta_map: dict[tuple[str, str], dict | None] = {}
            art_fkeys = [k for k, v in unique_fetches.items() if not v["is_pack"] and v["art_id"]]
            if art_fkeys:
                meta_sem = asyncio.Semaphore(4)

                async def _lookup_art_meta(fkey: tuple[str, str], aid: str) -> tuple[tuple[str, str], Any]:
                    async with meta_sem:
                        try:
                            return fkey, await loadable(call, aid)
                        except Exception as exc:  # noqa: BLE001
                            return fkey, exc

                for fkey, mres in await asyncio.gather(
                    *(_lookup_art_meta(k, str(unique_fetches[k]["art_id"])) for k in art_fkeys)
                ):
                    if isinstance(mres, Exception):
                        fetched[fkey] = mres
                    elif not mres:
                        fetched[fkey] = FileNotFoundError(
                            f"{unique_fetches[fkey]['kind_label']} artifact isn't available here"
                        )
                    else:
                        art_meta_map[fkey] = mres

            pre_caller_bytes = 0
            pre_pack_bytes = 0
            for fkey, spec in unique_fetches.items():
                if fkey in fetched:
                    continue
                if spec["is_pack"]:
                    st_sz = _stat_local_uri_file(spec["uri"])
                    if st_sz is not None:
                        if st_sz > spec["max_bytes"]:
                            fetched[fkey] = ValueError(
                                f"{spec['kind_label']} exceeds maximum size ({spec['max_bytes']} bytes)"
                            )
                            continue
                        pre_pack_bytes += st_sz
                elif spec["art_id"]:
                    art_m = art_meta_map.get(fkey)
                    decl = art_m.get("size_bytes") if isinstance(art_m, dict) else None
                    if isinstance(decl, int) and decl >= 0:
                        if decl > spec["max_bytes"]:
                            fetched[fkey] = ValueError(
                                f"{spec['kind_label']} exceeds maximum size ({spec['max_bytes']} bytes)"
                            )
                            continue
                        pre_caller_bytes += decl
                elif spec["path"]:
                    st_sz = _stat_local_sandbox_file(held, spec["path"])
                    if st_sz is not None:
                        if st_sz > spec["max_bytes"]:
                            fetched[fkey] = ValueError(
                                f"{spec['kind_label']} exceeds maximum size ({spec['max_bytes']} bytes)"
                            )
                            continue
                        pre_caller_bytes += st_sz

            if pre_caller_bytes > budget["max_total_bytes"]:
                raise ValueError(
                    f"total attached assets exceed maximum aggregate size ({budget['max_total_bytes']} bytes)"
                )
            if pre_pack_bytes > pack_budget["max_total_bytes"]:
                raise ValueError(
                    f"total attached assets exceed maximum aggregate size ({pack_budget['max_total_bytes']} bytes)"
                )

            pending_fetches = [(k, v) for k, v in unique_fetches.items() if k not in fetched]
            if pending_fetches:
                fetch_sem = asyncio.Semaphore(4)
                running_bytes = {"caller": 0, "pack": 0}

                async def _do_fetch(fkey: tuple[str, str], spec: dict[str, Any]) -> tuple[tuple[str, str], Any]:
                    async with fetch_sem:
                        bucket = "pack" if spec["is_pack"] else "caller"
                        max_tot = pack_budget["max_total_bytes"] if spec["is_pack"] else budget["max_total_bytes"]
                        remaining = max_tot - running_bytes[bucket]
                        if remaining <= 0:
                            return fkey, ValueError(
                                f"total attached assets exceed maximum aggregate size ({max_tot} bytes)"
                            )
                        eff_max = min(spec["max_bytes"], remaining)
                        try:
                            if spec["is_pack"]:
                                res = await _fetch_slide_pack_blob_raw(
                                    spec["uri"], max_bytes=eff_max, kind_label=spec["kind_label"]
                                )
                                running_bytes[bucket] += len(res)
                            else:
                                res = await _fetch_optional_asset_raw(
                                    call,
                                    held,
                                    path=spec["path"],
                                    artifact_id=spec["art_id"],
                                    max_bytes=eff_max,
                                    kind_label=spec["kind_label"],
                                    preloaded_art=art_meta_map.get(fkey),
                                )
                                running_bytes[bucket] += len(res[0])
                            return fkey, res
                        except Exception as exc:  # noqa: BLE001
                            return fkey, exc

                for fkey, res in await asyncio.gather(*(_do_fetch(k, v) for k, v in pending_fetches)):
                    fetched[fkey] = res

        # M1 IFC guarantee: record labels/inputs of EVERY successfully loaded artifact BEFORE raising any error.
        pack_labels_all = [int(x) for x in (slide_pack_rec.get("label_ids") or [])] if slide_pack_rec else []
        for slot in slots:
            res = fetched.get(slot["fkey"])
            if isinstance(res, Exception) or res is None:
                continue
            if slot["is_pack"]:
                extra_labels.extend(pack_labels_all)
            else:
                _, _, lbls, art_rec = res
                extra_labels.extend(lbls)
                aid = slot.get("art_id")
                if art_rec and aid and aid not in seen_art_ids:
                    seen_art_ids.add(aid)
                    art_inputs.append((aid, art_rec))

        # Apply budgets, deduplication, validation, and canonical key/digest ordering sequentially.
        custom_font_keys: list[list[str]] = []
        slide_image_keys: dict[str, str] = {}
        try:
            for slot in slots:
                fkey = slot["fkey"]
                res = fetched[fkey]
                if isinstance(res, Exception):
                    raise res
                role = slot["role"]
                if slot["is_pack"]:
                    data_b: bytes = res
                    if len(data_b) > slot["max_bytes"]:
                        raise ValueError(f"{slot['kind_label']} exceeds maximum size ({slot['max_bytes']} bytes)")
                    pcache = pack_budget["cache"]
                    if fkey in pcache:
                        bkey = pcache[fkey]
                    else:
                        if pack_budget["total_bytes"] + len(data_b) > pack_budget["max_total_bytes"]:
                            raise ValueError(
                                f"total attached assets exceed maximum aggregate size ({pack_budget['max_total_bytes']} bytes)"
                            )
                        pack_budget["total_bytes"] += len(data_b)
                        bkey = f"pk{len(pcache)}"
                        pcache[fkey] = bkey
                    name = slot["display_name"]
                    _track_loaded(data_b, name, pack_labels_all, None, None, bkey)
                else:
                    data_b, name, lbls, art_rec = res
                    if len(data_b) > slot["max_bytes"]:
                        raise ValueError(f"{slot['kind_label']} exceeds maximum size ({slot['max_bytes']} bytes)")
                    ccache = budget["cache"]
                    if fkey in ccache:
                        bkey = ccache[fkey]
                    else:
                        if budget["total_bytes"] + len(data_b) > budget["max_total_bytes"]:
                            raise ValueError(
                                f"total attached assets exceed maximum aggregate size ({budget['max_total_bytes']} bytes)"
                            )
                        budget["total_bytes"] += len(data_b)
                        bkey = f"b{len(ccache)}"
                        ccache[fkey] = bkey
                    _track_loaded(data_b, name, lbls, art_rec, slot.get("art_id"), bkey)

                sha16 = hashlib.sha256(data_b).hexdigest()[:16]
                if role == "template":
                    await _run_in_fresh_thread(validate_office_input_bounds, data_b)
                    template_bytes = data_b
                    worker_extras["template_key"] = bkey
                    if slot["is_pack"] and slide_pack_rec is not None:
                        digests.append(
                            f"pack:{slide_pack_rec.get('pack_id')}:v{slide_pack_rec.get('version', 1)}:{sha16}"
                        )
                    else:
                        digests.append(f"tpl:{sha16}")
                elif role == "logo":
                    worker_extras["logo_key"] = bkey
                    digests.append(f"logo:{sha16}")
                elif role == "logo_dark":
                    worker_extras["logo_dark_key"] = bkey
                    digests.append(f"logo_dark:{sha16}")
                elif role == "font":
                    validate_font_bytes(data_b)
                    custom_font_keys.append([posixpath.basename(name), bkey])
                    digests.append(f"font:{sha16}")
                elif role == "slide_image":
                    idx = int(slot["meta"])
                    slide_image_keys[str(idx)] = bkey
                    digests.append(f"img{idx}:{sha16}")

            if custom_font_keys:
                worker_extras["custom_font_keys"] = custom_font_keys
            if slide_image_keys:
                worker_extras["slide_image_keys"] = slide_image_keys
            if asset_blobs_b64:
                worker_extras["asset_blobs_b64"] = asset_blobs_b64
        except (FileNotFoundError, ValueError) as exc:
            if extra_labels or art_inputs:
                raise _AssetLoadError(str(exc), extra_labels, art_inputs) from exc
            raise

        return worker_extras, template_bytes, sorted(set(extra_labels)), art_inputs, input_names, digests

    async def _check_gate(
        call: Call,
        tool_name: str,
        gate_args: dict[str, Any],
        labels: list[int],
        *,
        action_label: str,
        labeled_err: bool = False,
    ) -> CallToolResult | None:
        """Enforce a declarative approval gate; return None when approved/ok, or the refusal/park result."""
        gate = await core.check_tool_approval(call.claims.task_id, tool_name, gate_args)
        gstatus = gate.get("status")
        if gstatus == "approval_required" and gate.get("approval_id"):
            return _approval_required_result(call, labels, gate["approval_id"])
        if gstatus in ("declined", "blocked"):
            msg = str(gate.get("reason") or f"{action_label} declined by approval policy")
            return await labeled_error(call, labels, msg) if labeled_err else text_result(msg, is_error=True)
        if gstatus not in ("ok", "approved"):
            msg = f"{action_label} refused: unexpected approval gate state"
            return await labeled_error(call, labels, msg) if labeled_err else text_result(msg, is_error=True)
        return None

    async def _run_office_read(
        tool_name: str,
        worker_op: str,
        *,
        path: str | None,
        artifact_id: str | None,
        action_label: str,
        worker_params: dict[str, Any],
        event_detail: dict[str, Any] | None = None,
        with_evidence: bool = False,
    ) -> CallToolResult:
        try:
            call = await guard.check(tool_name)
            async with sessions.use(call, tool_name) as held:
                data, src_name, pre_labels, art = await _load_office_input(
                    call, held, path, artifact_id, taint_now=False
                )
                gate_args: dict[str, Any] = {"name": src_name, "bytes": len(data)}
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                else:
                    gate_args["path"] = src_name
                gated = await _check_gate(
                    call, f"sandbox.{tool_name}", gate_args, pre_labels, action_label=action_label
                )
                if gated is not None:
                    return gated

                await sessions.taint(call, held, art["label_ids"] if art else None)
                if art and artifact_id:
                    await sessions.record_input(held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"]))
                labels = await sessions.sync_reads(call, held)
                try:
                    await _run_in_fresh_thread(validate_office_input_bounds, data)
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        worker_op,
                        data=data,
                        params={"filename": src_name, **worker_params},
                    )
                    result_obj = _cap_server_inspect_payload(worker_res["result"])
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"{action_label} failed: {exc}")

                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    tool_name,
                    {"source": src_name, **(event_detail or {"bytes": len(data)})},
                    root_task_id=call.claims.root_task,
                )
                if not with_evidence:
                    return await out(call, held, labels, {**result_obj, "source": src_name})
                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                safe_src = _redact_evidence_text(src_name, 300, extra_rx)
                ev = {
                    "kind": "sandbox_cell",
                    "title": _redact_evidence_text(f"Office inspect {posixpath.basename(src_name)}", 200, extra_rx),
                    "inputs": [safe_src],
                    "code": _redact_evidence_text(f"# Extend-HQ Office Inspect on {src_name}", 500, extra_rx),
                    "stdout": _redact_evidence_text(
                        f"Inspected {posixpath.basename(src_name)} ({len(data)} bytes)", 500, extra_rx
                    ),
                    "exit_code": 0,
                }
                return await out(
                    call,
                    held,
                    labels,
                    {**result_obj, "source": src_name},
                    object_ref=f"office:inspect:{_name(src_name, None)}",
                    evidence=ev,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except (SessionBusy, FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)

    async def _save_refused(call: Call, labels: list[int], exc: httpx.HTTPStatusError) -> CallToolResult:
        """Core's own words when a newer version of the file was saved: they say which one to use now. Raises anything else."""
        try:
            detail = exc.response.json()["detail"]
            message = detail["message"] if exc.response.status_code == 409 else None
        except (ValueError, KeyError, TypeError):
            message = None
        if not isinstance(message, str):
            raise exc
        return await labeled_error(call, labels, message)

    async def _finalize_office_output(
        call: Call,
        held: SessionLease,
        labels: list[int],
        *,
        tool_name: str,
        action_label: str,
        data: bytes,
        fmt: str,
        dest: str,
        fname: str,
        extra_rx: str,
        created_iso: str,
        prov: DeliverableProvenance,
        gate_args: dict[str, Any],
        export_artifact: bool,
        artifact_title: str | None,
        parent_artifact_id: str | None,
        event_detail: dict[str, Any],
        ev_title: str,
        ev_code: str,
        ev_stdout_prefix: str,
        ev_inputs_prefix: list[str] | None,
        ev_extra: dict[str, Any] | None,
        payload_extra: dict[str, Any],
        object_ref: str,
        cited: list[str] | None = None,
        pre_scanned: bool = False,
    ) -> CallToolResult:
        if not pre_scanned:
            scanner = _scan_zip_xml if fmt in ("docx", "xlsx", "pptx") else _scan_export_normalized
            blocked = await _run_in_fresh_thread(scanner, data, extra_regex=extra_rx)
            if blocked:
                return await labeled_error(call, labels, blocked)

        if export_artifact and parent_artifact_id is not None:
            # Ask before anybody approves it and before the file is stored; core checks again when it saves.
            try:
                await core.artifact(parent_artifact_id, task_id=call.claims.task_id, to_revise=True)
            except httpx.HTTPStatusError as exc:
                return await _save_refused(call, labels, exc)

        content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
        gated = await _check_gate(
            call,
            f"sandbox.{tool_name}",
            {**gate_args, "bytes": len(data), "content_sha256": content_sha256},
            labels,
            action_label=action_label,
            labeled_err=True,
        )
        if gated is not None:
            return gated

        if cited is None:
            _, cited = await _provenance_for(call, created_iso=created_iso, include_sources=True)
        await backend.put_file(held.handle, dest, data)
        save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
        artifact_ids: list[str] = []
        new_artifact_id: str | None = None
        if export_artifact:
            uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
            create_kw: dict[str, Any] = {
                "space_id": call.claims.space,
                "epoch": call.claims.epoch,
                "task_id": call.claims.task_id,
                "label_ids": labels,
                "uri": uri,
                "kind": fmt,
                "name": fname,
                "size_bytes": len(data),
                "content_sha256": content_sha256,
                "render_mode": fmt,
                "revise_same_name": True,
            }
            if artifact_title is not None:
                create_kw["title"] = artifact_title
            if parent_artifact_id is not None:
                create_kw["parent_artifact_id"] = parent_artifact_id
            try:
                new_artifact_id = await core.create_artifact(**create_kw)
            except httpx.HTTPStatusError as exc:
                return await _save_refused(call, labels, exc)
            artifact_ids.append(new_artifact_id)
        await store.event(
            held.sandbox_id,
            held.session_id,
            call.claims.task_id,
            tool_name,
            {**event_detail, "artifact_id": new_artifact_id, "format": fmt, "bytes": len(data), "sources": cited[:50]},
            root_task_id=call.claims.root_task,
        )
        ev_inputs = [*(ev_inputs_prefix or []), *cited][:20]
        ev: dict[str, Any] = {
            "kind": "sandbox_cell",
            "title": _redact_evidence_text(ev_title, 200, extra_rx),
            **(ev_extra or {}),
            "format": fmt,
            "artifact_id": new_artifact_id,
            "watermark": _redact_evidence_text(prov.watermark, 500, extra_rx),
            "inputs": [_redact_evidence_text(c, 200, extra_rx) for c in ev_inputs],
            "code": _redact_evidence_text(ev_code, 500, extra_rx),
            "stdout": _redact_evidence_text(
                f"{ev_stdout_prefix} ({len(data)} bytes, sha256={content_sha256[:23]}…)", 500, extra_rx
            ),
            "exit_code": 0,
        }
        payload_out: dict[str, Any] = {
            **payload_extra,
            "name": fname,
            "format": fmt,
            "bytes": len(data),
            "content_sha256": content_sha256,
            "watermark": prov.watermark,
            "sources": cited,
        }
        if new_artifact_id:
            payload_out["artifact_id"] = new_artifact_id
        return await out(
            call,
            held,
            labels,
            payload_out,
            artifact_ids=artifact_ids or None,
            object_ref=object_ref,
            evidence=ev,
            save=save_report,
        )

    @server.tool(
        name="office_slide_packs",
        description=(
            "List and search approved corporate PowerPoint slide packs (global firm defaults and division/group/space "
            "variants) available in this workspace. Shows each pack's `slug`, `scope`, whether it is the active "
            "`is_effective_default`, `when_to_use` guidance, layout count, theme colors/fonts, and harvested corporate "
            "icon categories & sample labels. Pass a pack's `slug` to `office_slide_pack_inspect` to browse its layouts "
            "and accessible corporate icons, or to `office_create(format='pptx', slide_pack='<slug>')`."
        ),
    )
    async def office_slide_packs(query: str = "") -> CallToolResult:
        try:
            call = await guard.check("office_slide_packs")
        except PermissionError as exc:
            return refused(exc)
        lister = getattr(core, "list_task_slide_packs", None)
        if lister is None:
            return text_result(json.dumps({"slide_packs": [], "effective_default_slug": None}))
        try:
            packs = await lister(call.claims.task_id)
        except httpx.HTTPStatusError as exc:
            if exc.response.status_code == 404:
                return text_result(json.dumps({"slide_packs": [], "effective_default_slug": None}))
            return text_result(f"could not list corporate slide packs: HTTP {exc.response.status_code}", is_error=True)
        except httpx.HTTPError:
            return text_result("could not list corporate slide packs right now", is_error=True)

        permitted_set = set(call.permitted)
        visible: list[dict[str, Any]] = []
        q_low = (query or "").strip().lower()
        q_toks = [t for t in re.findall(r"[a-z0-9]+", q_low) if len(t) >= 2]
        eff_default_slug: str | None = None
        all_labels: set[int] = set()
        for p in packs or []:
            if not isinstance(p, dict):
                continue
            pl = [int(x) for x in (p.get("label_ids") or [])]
            if pl and not (set(pl) <= permitted_set):
                continue
            if p.get("is_effective_default"):
                eff_default_slug = str(p.get("slug") or "")
            if q_low:
                hay = " ".join(
                    [
                        str(p.get("slug") or ""),
                        str(p.get("name") or ""),
                        str(p.get("description") or ""),
                        str(p.get("when_to_use") or ""),
                        str(p.get("scope_label") or ""),
                        " ".join(str(t) for t in (p.get("tags") or [])),
                        " ".join(str(c) for c in (p.get("icon_categories") or [])),
                        " ".join(str(ic) for ic in (p.get("sample_icon_labels") or [])),
                    ]
                ).lower()
                if q_low not in hay and not (q_toks and any(t in hay for t in q_toks)):
                    continue
            all_labels.update(pl)
            visible.append(
                {
                    "pack_id": p.get("pack_id"),
                    "slug": p.get("slug"),
                    "name": p.get("name"),
                    "scope": p.get("scope"),
                    "scope_label": p.get("scope_label"),
                    "is_default": bool(p.get("is_default")),
                    "is_effective_default": bool(p.get("is_effective_default")),
                    "description": p.get("description") or "",
                    "when_to_use": p.get("when_to_use") or "",
                    "tags": list(p.get("tags") or []),
                    "layout_count": int(p.get("layout_count") or 0),
                    "sample_slide_count": int(p.get("sample_slide_count") or 0),
                    "icon_count": int(p.get("icon_count") or 0),
                    "icon_categories": list(p.get("icon_categories") or []),
                    "sample_icon_labels": list(p.get("sample_icon_labels") or [])[:16],
                    "theme_summary": p.get("theme_summary") or {},
                    "has_logos": bool(p.get("has_logo_light") or p.get("has_logo_dark")),
                    "font_count": int(p.get("font_count") or 0),
                    "version": int(p.get("version") or 1),
                }
            )
        payload = {
            "effective_default_slug": eff_default_slug,
            "slide_packs": visible[:25],
        }
        return await labeled_result(
            call,
            core,
            SERVER,
            [],
            extra_label_ids=sorted(all_labels),
            payload=[payload],
            extra_object_ref="slide_packs:list",
        )

    @server.tool(
        name="office_slide_pack_inspect",
        description=(
            "Inspect an approved corporate PowerPoint slide pack by `slug` or `pack_id` (omit `slide_pack` to inspect "
            "this workspace's active default slide pack). Returns its corporate theme colors & fonts, all named Slide "
            "Layouts with roles & placeholders, cloneable sample slides (marking icon-library sheets), and searchable "
            "accessibility-labeled corporate icons (`icon_query` filters icons by label, alt text, or category). "
            "Use returned icon `id` or `label` directly in `office_create` / `office_mutate`."
        ),
    )
    async def office_slide_pack_inspect(
        slide_pack: str | None = None,
        icon_query: str = "",
        include_layouts: bool = True,
        include_icons: bool = True,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_slide_pack_inspect")
        except PermissionError as exc:
            return refused(exc)
        try:
            pack = await _resolve_slide_pack_for_call(call, ref=slide_pack.strip() if slide_pack else None)
        except ValueError as exc:
            return text_result(f"slide pack inspect failed: {exc}", is_error=True)
        if not pack:
            return text_result("no matching corporate slide pack is available here", is_error=True)

        pack_labels = sorted({int(x) for x in (pack.get("label_ids") or [])})
        cat = pack.get("catalog") if isinstance(pack.get("catalog"), dict) else {}
        if not cat and pack.get("template_uri"):
            # Fallback: inspect live in isolated executor if pack was registered without a cached catalog
            try:
                async with sessions.use(call, "office_slide_pack_inspect") as held:
                    tpl_b, _ = await _load_slide_pack_blob(
                        str(pack["template_uri"]),
                        max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
                        kind_label="corporate slide pack template",
                        budget={"total_bytes": 0, "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES},
                    )
                    await sessions.taint(call, held, pack_labels or None)
                    wres = await run_office_in_executor(
                        backend,
                        held.handle,
                        "inspect_pptx_template",
                        data=tpl_b,
                        params={"filename": str(pack.get("template_filename") or "pack.potx")},
                    )
                    cat = wres.get("result") if isinstance(wres.get("result"), dict) else {}
            except (ValueError, OfficeWorkerError, SessionBusy) as exc:
                return await labeled_error(call, pack_labels, f"slide pack inspect failed: {exc}")

        raw_icons = cat.get("icons") if isinstance(cat.get("icons"), list) else []
        matched_icons = search_harvested_icons(raw_icons, icon_query, limit=60) if include_icons else []
        raw_layouts = cat.get("layouts") if isinstance(cat.get("layouts"), list) else []
        raw_samples = cat.get("sample_slides") if isinstance(cat.get("sample_slides"), list) else []

        detail: dict[str, Any] = {
            "pack_id": pack.get("pack_id"),
            "slug": pack.get("slug"),
            "name": pack.get("name"),
            "scope": pack.get("scope"),
            "scope_label": pack.get("scope_label"),
            "is_default": bool(pack.get("is_default")),
            "is_effective_default": bool(pack.get("is_effective_default")),
            "description": pack.get("description") or "",
            "when_to_use": pack.get("when_to_use") or "",
            "brand_name": pack.get("brand_name") or "",
            "footer_text": pack.get("footer_text") or "",
            "has_logo_light": bool(pack.get("has_logo_light")),
            "has_logo_dark": bool(pack.get("has_logo_dark")),
            "font_filenames": list(pack.get("font_filenames") or []),
            "version": int(pack.get("version") or 1),
            "slide_size": cat.get("slide_size") or {},
            "styling_mode": cat.get("styling_mode") or "theme_master",
            "theme": cat.get("theme") or pack.get("theme_summary") or {},
            "layout_count": int(cat.get("layout_count") or len(raw_layouts)),
            "sample_slides": raw_samples[:25],
            "icon_count": int(cat.get("icon_count") or len(raw_icons)),
            "icon_categories": list(cat.get("icon_categories") or pack.get("icon_categories") or []),
        }
        if include_layouts:
            detail["layouts"] = raw_layouts[:40]
        if include_icons:
            detail["icons"] = matched_icons
            if icon_query:
                detail["icon_query"] = icon_query
                detail["icon_match_count"] = len(matched_icons)

        # Hard cap serialized response strictly under MAX_INSPECT_JSON_BYTES
        def _detail_bytes() -> int:
            return len(json.dumps(detail, default=str).encode("utf-8"))

        if _detail_bytes() > MAX_INSPECT_JSON_BYTES:
            if include_icons and len(detail.get("icons", [])) > 25:
                detail["icons"] = detail["icons"][:25]
                detail["icons_truncated"] = True
            if include_layouts and _detail_bytes() > MAX_INSPECT_JSON_BYTES:
                detail["layouts"] = [
                    {k: ly[k] for k in ("index", "name", "role", "master") if isinstance(ly, dict) and k in ly}
                    for ly in detail.get("layouts", [])
                ]
                detail["layouts_compacted"] = True
            while _detail_bytes() > MAX_INSPECT_JSON_BYTES and detail.get("icons"):
                detail["icons"] = detail["icons"][: max(0, len(detail["icons"]) // 2)]
                detail["icons_truncated"] = True
            while _detail_bytes() > MAX_INSPECT_JSON_BYTES and detail.get("sample_slides"):
                detail["sample_slides"] = detail["sample_slides"][: max(0, len(detail["sample_slides"]) // 2)]
            while _detail_bytes() > MAX_INSPECT_JSON_BYTES and detail.get("layouts"):
                detail["layouts"] = detail["layouts"][: max(0, len(detail["layouts"]) // 2)]
                detail["layouts_compacted"] = True
            if _detail_bytes() > MAX_INSPECT_JSON_BYTES:
                for trim_k in ("description", "when_to_use"):
                    if isinstance(detail.get(trim_k), str) and len(detail[trim_k]) > 200:
                        detail[trim_k] = detail[trim_k][:200]

        return await labeled_result(
            call,
            core,
            SERVER,
            [],
            extra_label_ids=pack_labels,
            payload=[detail],
            extra_object_ref=f"slide_pack:{pack.get('pack_id')}@v{pack.get('version', 1)}",
        )

    @server.tool(
        name="office_inspect",
        description=(
            "Inspect a Word (.docx/.doc/.odt), Excel (.xlsx/.xlsm/.xlsb/.xls/.csv), or PowerPoint "
            "(.pptx/.potx/.ppt/.odp/.odg) file using Extend-HQ's Rust processors (extend-pages, duke-sheets, "
            "extend-slides). Returns structured blocks/sheets/slides, evaluated Excel formulas, comments, "
            "tracked revisions, citation sourceRefs, and for PowerPoint files `template_info` (slide dimensions, "
            "corporate theme colors & fonts, named Slide Layouts with placeholders/roles, styling mode, and sample slides). "
            "Pass `template_only=True` on large PowerPoint templates to return full `template_info` without slide text blocks."
        ),
    )
    async def office_inspect(
        path: str | None = None,
        artifact_id: str | None = None,
        sheet_name: str | None = None,
        include_revisions: bool = True,
        include_notes: bool = True,
        export_html: bool = False,
        table_format: Literal["html", "markdown", "csv"] = "markdown",
        template_only: bool = False,
    ) -> CallToolResult:
        return await _run_office_read(
            "office_inspect",
            "inspect",
            path=path,
            artifact_id=artifact_id,
            action_label="office inspect",
            worker_params={
                "sheet_name": sheet_name,
                "include_revisions": include_revisions,
                "include_notes": include_notes,
                "export_html": export_html,
                "table_format": table_format,
                "template_only": template_only,
            },
            with_evidence=True,
        )

    @server.tool(
        name="office_preview_slides",
        description=(
            "Render approximate offline PNG/JPEG slide previews of a PowerPoint (.pptx/.potx) deck AND run automated "
            "geometric/visual QA (checking text overflow, title/body/table overlap, edge clipping, WCAG contrast, "
            "invisible accents, and table cramping). Previews are an offline raster approximation (useful for spotting "
            "layout, spacing, clipping, and color issues; font substitution, rotation, picture backgrounds, and native "
            "XML charts are approximate). Call this after `office_create(format='pptx')` or `office_mutate` to inspect "
            "your slides before delivering. Renders up to 6 slides per call; pass 0-based `slides` (e.g. `[6, 7, 8]`) "
            "to inspect remaining slides in longer decks."
        ),
    )
    async def office_preview_slides(
        path: str | None = None,
        artifact_id: str | None = None,
        slides: list[int] | None = None,
        include_qa: bool = True,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_preview_slides")
            async with sessions.use(call, "office_preview_slides") as held:
                data, src_name, pre_labels, art = await _load_office_input(
                    call, held, path, artifact_id, taint_now=False
                )
                gate_args: dict[str, Any] = {"name": src_name, "bytes": len(data)}
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                else:
                    gate_args["path"] = src_name
                gated = await _check_gate(
                    call, "sandbox.office_preview_slides", gate_args, pre_labels, action_label="office preview slides"
                )
                if gated is not None:
                    return gated

                await sessions.taint(call, held, art["label_ids"] if art else None)
                if art and artifact_id:
                    await sessions.record_input(
                        held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"])
                    )
                labels = await sessions.sync_reads(call, held)
                norm_slides: list[int] | None = None
                if slides is not None:
                    norm_slides = []
                    for s_i in slides[:12]:
                        if isinstance(s_i, bool) or not isinstance(s_i, int):
                            return await labeled_error(call, labels, "slides must be a list of 0-based integer slide indices")
                        if s_i < 0:
                            return await labeled_error(call, labels, "slides indices must be non-negative")
                        norm_slides.append(s_i)
                try:
                    await _run_in_fresh_thread(validate_office_input_bounds, data)
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "preview_slides",
                        data=data,
                        params={
                            "filename": src_name,
                            "slides": norm_slides,
                            "max_slides": 6,
                            "width_px": 1200,
                            "include_qa": bool(include_qa),
                        },
                    )
                    res_obj = worker_res.get("result")
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"office preview slides failed: {exc}")
                if not isinstance(res_obj, dict):
                    return await labeled_error(call, labels, "office preview slides failed: preview worker returned invalid payload")

                # Strictly validate & cap every image returned from the untrusted executor sandbox
                img_blocks: list[ImageContent] = []
                rendered_meta: list[dict[str, Any]] = []
                dropped_slides: list[dict[str, Any]] = []
                preview_warnings: list[str] = []
                total_img_bytes = 0
                for raw_im in (res_obj.get("images") or [])[:6]:
                    if not isinstance(raw_im, dict):
                        continue
                    s_idx = int(raw_im.get("slide_index", 0)) if isinstance(raw_im.get("slide_index"), int) else 0
                    mime = str(raw_im.get("mime_type") or "")
                    b64_s = raw_im.get("data_b64")
                    if mime not in ("image/png", "image/jpeg") or not isinstance(b64_s, str) or not b64_s:
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_image_payload"})
                        continue
                    if len(b64_s) > 450_000:
                        dropped_slides.append({"slide_index": s_idx, "reason": "image_exceeds_size_cap"})
                        continue
                    try:
                        raw_bytes = base64.b64decode(b64_s, validate=True)
                    except ValueError:
                        log.debug("dropping invalid base64 preview image")
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_base64"})
                        continue
                    if mime == "image/png" and not raw_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_png_magic"})
                        continue
                    if mime == "image/jpeg" and not raw_bytes.startswith(b"\xff\xd8\xff"):
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_jpeg_magic"})
                        continue
                    if total_img_bytes + len(raw_bytes) > 1_800_000:
                        dropped_slides.append({"slide_index": s_idx, "reason": "aggregate_preview_cap"})
                        continue
                    total_img_bytes += len(raw_bytes)
                    img_blocks.append(ImageContent(type="image", data=b64_s, mimeType=mime))
                    rendered_meta.append(
                        {
                            "slide_index": s_idx,
                            "slide_number": s_idx + 1,
                            "width_px": int(raw_im.get("width_px", 0)) if isinstance(raw_im.get("width_px"), int) else 0,
                            "height_px": int(raw_im.get("height_px", 0)) if isinstance(raw_im.get("height_px"), int) else 0,
                            "mime_type": mime,
                            "bytes": len(raw_bytes),
                        }
                    )
                if dropped_slides:
                    preview_warnings.append(
                        f"{len(dropped_slides)} slide preview image(s) omitted due to size or validation limits; inspect `qa` or request individual slide indices."
                    )

                raw_sz = res_obj.get("slide_size") if isinstance(res_obj.get("slide_size"), dict) else {}
                summary_payload: dict[str, Any] = {
                    "source": src_name,
                    "slide_count": int(res_obj.get("slide_count", 0))
                    if isinstance(res_obj.get("slide_count"), int)
                    else len(rendered_meta),
                    "rendered_slides": rendered_meta,
                    **({"dropped_slides": dropped_slides} if dropped_slides else {}),
                    **({"warnings": preview_warnings} if preview_warnings else {}),
                    "slide_size": {
                        "width_emu": int(raw_sz.get("width_emu", 0)) if isinstance(raw_sz.get("width_emu"), int) else 0,
                        "height_emu": int(raw_sz.get("height_emu", 0)) if isinstance(raw_sz.get("height_emu"), int) else 0,
                        "aspect": str(raw_sz.get("aspect") or "")[:32],
                    },
                }
                qa_clean = _sanitize_qa_report(res_obj.get("qa"))
                if qa_clean is not None:
                    summary_payload["qa"] = qa_clean

                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "office_preview_slides",
                    {"source": src_name, "rendered": len(img_blocks), "qa_score": qa_clean["score"] if qa_clean else None},
                    root_task_id=call.claims.root_task,
                )
                base_res = await out(
                    call,
                    held,
                    labels,
                    summary_payload,
                    object_ref=f"office:preview:{_name(src_name, None)}",
                )
                return CallToolResult(
                    content=[*base_res.content, *img_blocks],
                    isError=base_res.is_error,
                    _meta=base_res.meta,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except (SessionBusy, FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="office_export_html",
        description=(
            "Extract clean HTML, Markdown, or CSV content from a Word (.docx/.doc/.odt), PowerPoint "
            "(.pptx/.ppt/.odp), or Excel (.xlsx/.xlsb/.xls/.csv) file via Extend-HQ's processors."
        ),
    )
    async def office_export_html(
        path: str | None = None,
        artifact_id: str | None = None,
        table_format: Literal["html", "markdown", "csv"] = "markdown",
        include_revisions: bool = False,
        include_notes: bool = True,
        sheet_name: str | None = None,
    ) -> CallToolResult:
        return await _run_office_read(
            "office_export_html",
            "export_content",
            path=path,
            artifact_id=artifact_id,
            action_label="office export",
            worker_params={
                "table_format": table_format,
                "include_revisions": include_revisions,
                "include_notes": include_notes,
                "sheet_name": sheet_name,
            },
            event_detail={"table_format": table_format},
        )

    @server.tool(
        name="office_create",
        description=(
            "Create an executive-grade Word (.docx), Excel (.xlsx with live evaluated formulas via DukeSheets), or "
            "corporate-branded PowerPoint (.pptx with corporate template inheritance, custom Brand Kits, vector icons, "
            "logos, images, KPI cards, high-DPI charts, styled tables, multi-column cards, icon grids, process timelines, "
            "callouts, and speaker notes) file using Extend-HQ processors, with embedded provenance and DLP scanning.\n"
            "For XLSX `tables`: `{name?, columns: [...], rows: [[...]], total_row?: bool}`; `total_row` (off by default) adds a "
            "Total row. Give percentages as fractions (0.25) under a header with '%'.\n"
            "For PPTX corporate templates & branding:\n"
            "- Approved corporate slide packs: if this workspace has a global/division/group/space default slide pack, "
            "`office_create(format='pptx')` automatically uses it (with its Slide Masters, layouts, theme, logos, fonts, "
            "and accessibility-labeled corporate icons!). Pass `slide_pack='<slug>'` to pick a specific approved variant "
            "(discover packs with `office_slide_packs`, inspect layouts & icons with `office_slide_pack_inspect`), or "
            "`slide_pack='none'` / `use_default_slide_pack=False` to opt out.\n"
            "- Or pass `template_artifact_id` or `template_path` (a corporate `.pptx` or `.potx` file uploaded to this room) "
            "to inherit its real Slide Master, named Slide Layouts, placeholders, slide dimensions, logos, theme colors, fonts, "
            "and harvested icons. Inspect the template first with `office_inspect(template_only=True)`.\n"
            "- Pass `theme` as a preset ('institutional', 'midnight', 'forest', 'executive_slate', 'burgundy', 'warm_sand', "
            "'cobalt_dark') OR a custom Brand Kit dict (`{primary, accent, bg?, is_dark?, heading_font?, body_font?, chart_palette?, ...}`), "
            "and/or `brand`: `{brand_name?, footer_text?, colors?: {...}, heading_font?, body_font?, logo_path?|logo_artifact_id?, "
            "logo_dark_path?|logo_dark_artifact_id?, logo_position?, logo_width_in?, font_paths?, font_artifact_ids?, "
            "use_theme_colors?, update_template_theme?: bool}` (set `update_template_theme: true` to also rewrite the template's "
            "`theme1.xml` color/font scheme).\n"
            "For PPTX, each item in `sections` is one slide and supports:\n"
            "- `heading` (str), optional `kicker`, `subtitle`, `layout` ('section' for divider, 'icon_grid', 'process', OR a template "
            "layout name/index/role like 'Two Content' or 'Title Only'), `notes` (speaker notes)\n"
            "- `clone_slide` (int, with template): clone a specific sample slide from the template intact, with optional "
            "`replacements` (`{find: replace}` or `[{find, replace, source_id?}]`), `shape_updates`, `table_updates`, and `image`\n"
            "- `metrics` (2-4 KPI cards): `{label, value, delta?, tone?: 'positive'|'negative'|'warning', icon?}`\n"
            "- `chart`: `{type: 'bar'|'horizontal_bar'|'grouped_bar'|'stacked_bar'|'line'|'area'|'donut'|'waterfall', "
            "title?, labels: [...], series: [{name, values: [...]}], value_prefix?, value_suffix?, totals?: [...]}` (auto-colored from brand/template)\n"
            "- `table`: `{columns: [...], rows: [[...]], total_row?: bool, footnote?: str}`\n"
            "- `columns` (2-3 cards): `{heading, icon?, bullets?: [...], text?, tone?}`\n"
            "- `icon_items` (or `items` with `icon`, 2-6 executive capability cards): `{icon, heading, text?, bullets?, tone?}`\n"
            "- `steps` (2-5 horizontal process/timeline stages): `{number?, date?, icon?, heading, text?, bullets?, tone?}`\n"
            "- `image`: `{path?|artifact_id?, caption?, position?: 'right'|'left'|'top'|'full', fit?: 'contain'|'cover'}`\n"
            "- `bullets` (supports `**Bold lead:** text`), `text`, `callout`: `{title?, text, tone?, icon?}`.\n"
            "Icons are offline vector shapes (e.g. dollar, trending_up, shield_check, users, building, globe, target, rocket, "
            "layers, lightbulb, clock, calendar, cpu, database, cloud, leaf, gavel, alert_triangle, check_circle — semantic aliases auto-resolve).\n"
            "Every created PPTX automatically returns a geometric/visual `qa` report (`score`, `passed`, `issues`); follow up with "
            "`office_preview_slides` to visually inspect rendered slide images and verify zero overlap or clipping."
        ),
    )
    async def office_create(
        format: Literal["docx", "xlsx", "pptx"],
        path: str,
        title: str,
        subtitle: str = "",
        sections: list[dict[str, Any]] | None = None,
        tables: list[dict[str, Any]] | None = None,
        assumptions: list[dict[str, Any]] | None = None,
        sheets: list[dict[str, Any]] | None = None,
        comments: list[dict[str, Any]] | None = None,
        theme: str | dict[str, Any] = "institutional",
        brand: dict[str, Any] | None = None,
        template_path: str | None = None,
        template_artifact_id: str | None = None,
        slide_pack: str | None = None,
        use_default_slide_pack: bool = True,
        skip_cover: bool = False,
        include_provenance_slide: bool = False,
        export_artifact: bool = True,
        artifact_name: str | None = None,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_create")
            async with sessions.use(call, "office_create") as held:
                dest = safe_user_path(path)
                fmt = format.lower().strip()
                if fmt not in ("docx", "xlsx", "pptx"):
                    return text_result("unsupported Office format; choose docx, xlsx, or pptx", is_error=True)
                if not dest.lower().endswith(f".{fmt}"):
                    dest = f"{dest}.{fmt}"

                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                raw_blob = json.dumps(
                    {
                        "title": title,
                        "subtitle": subtitle,
                        "sections": sections or [],
                        "tables": tables or [],
                        "assumptions": assumptions or [],
                        "sheets": sheets or [],
                        "comments": comments or [],
                        "theme": theme,
                        "brand": brand or {},
                    },
                    default=str,
                ).encode("utf-8", errors="replace")
                raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_blob, extra_regex=extra_rx)
                if raw_blocked:
                    return text_result(raw_blocked, is_error=True)

                template_bytes: bytes | None = None
                extra_asset_labels: list[int] = []
                asset_art_inputs: list[tuple[str, dict]] = []
                asset_input_names: list[str] = []
                asset_digests: list[str] = []
                resolved_slide_pack: dict[str, Any] | None = None
                is_auto_default_pack = False
                auto_pack_warnings: list[str] = []

                create_params: dict[str, Any] = {"format": fmt, "title": title, "subtitle": subtitle}
                if fmt == "xlsx":
                    create_params.update(
                        {"tables": tables, "assumptions": assumptions, "sheets": sheets, "template": "office_create_xlsx"}
                    )
                elif fmt == "docx":
                    create_params.update(
                        {"sections": sections, "tables": tables, "comments": comments, "template": "office_create_docx"}
                    )
                else:
                    # Resolve explicit corporate slide pack OR workspace default slide pack (space > group > division > global)
                    # Low 1: explicit `slide_pack='slug'` is honored even when `use_default_slide_pack=False`.
                    clean_pack_ref = (slide_pack or "").strip()
                    explicit_opt_out = clean_pack_ref.lower() in ("none", "off", "false")
                    if clean_pack_ref and not explicit_opt_out:
                        if template_path or template_artifact_id:
                            return text_result(
                                "office create failed: specify either slide_pack or template_path/template_artifact_id, not both",
                                is_error=True,
                            )
                        try:
                            resolved_slide_pack = await _resolve_slide_pack_for_call(call, ref=clean_pack_ref)
                        except ValueError as exc:
                            return text_result(f"office create failed: {exc}", is_error=True)
                        if resolved_slide_pack is None:
                            return text_result(
                                "office create failed: that corporate slide pack isn't available here",
                                is_error=True,
                            )
                    elif (
                        not template_path
                        and not template_artifact_id
                        and use_default_slide_pack
                        and not explicit_opt_out
                        and isinstance(theme, str)
                        and theme.strip().lower() == "institutional"
                        and not (isinstance(brand, dict) and brand.get("colors"))
                    ):
                        try:
                            resolved_slide_pack = await _resolve_slide_pack_for_call(call, ref=None)
                            is_auto_default_pack = resolved_slide_pack is not None
                        except ValueError:
                            log.warning("default corporate slide pack lookup failed; falling back to built-in theme")
                            resolved_slide_pack = None
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be resolved; used built-in theme"
                            )

                    try:
                        (
                            pptx_extras,
                            template_bytes,
                            extra_asset_labels,
                            asset_art_inputs,
                            asset_input_names,
                            asset_digests,
                        ) = await _resolve_pptx_brand_assets(
                            call,
                            held,
                            template_path=template_path,
                            template_artifact_id=template_artifact_id,
                            brand=brand,
                            sections=sections,
                            slide_pack_rec=resolved_slide_pack,
                        )
                    except (_AssetLoadError, FileNotFoundError, OSError, ValueError) as exc:
                        if is_auto_default_pack and resolved_slide_pack is not None:
                            # H4: A broken auto-default slide pack must NEVER hard-fail default deck creation;
                            # retry without the auto-default pack (if caller's own assets also fail, report that cleanly).
                            log.warning(
                                "default corporate slide pack %s failed asset loading; falling back to built-in theme",
                                resolved_slide_pack.get("pack_id"),
                            )
                            resolved_slide_pack = None
                            is_auto_default_pack = False
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be loaded and was skipped; used built-in theme"
                            )
                            try:
                                (
                                    pptx_extras,
                                    template_bytes,
                                    extra_asset_labels,
                                    asset_art_inputs,
                                    asset_input_names,
                                    asset_digests,
                                ) = await _resolve_pptx_brand_assets(
                                    call,
                                    held,
                                    template_path=None,
                                    template_artifact_id=None,
                                    brand=brand,
                                    sections=sections,
                                    slide_pack_rec=None,
                                )
                            except _AssetLoadError as exc2:
                                await sessions.taint(call, held, exc2.labels or None)
                                for art_id_in, art_rec in exc2.art_inputs:
                                    await sessions.record_input(
                                        held, art_id_in, str(art_rec["name"]), str(art_rec["name"]), list(art_rec["label_ids"])
                                    )
                                err_labels = await sessions.sync_reads(call, held)
                                return await labeled_error(call, err_labels, f"office create failed: {exc2}")
                            except (FileNotFoundError, ValueError) as exc2:
                                return text_result(f"office create failed: {exc2}", is_error=True)
                        elif isinstance(exc, _AssetLoadError):
                            await sessions.taint(call, held, exc.labels or None)
                            for art_id_in, art_rec in exc.art_inputs:
                                await sessions.record_input(
                                    held, art_id_in, str(art_rec["name"]), str(art_rec["name"]), list(art_rec["label_ids"])
                                )
                            err_labels = await sessions.sync_reads(call, held)
                            return await labeled_error(call, err_labels, f"office create failed: {exc}")
                        elif isinstance(exc, OSError) and (exc.errno is not None or exc.filename is not None):
                            # v2 High 1: only sanitize raw OS filesystem errors; preserve deliberate FileNotFoundError messages!
                            return text_result("office create failed: attached asset could not be read", is_error=True)
                        else:
                            return text_result(f"office create failed: {exc}", is_error=True)
                    create_params.update(
                        {
                            "sections": sections,
                            "tables": tables,
                            "template": "office_create_pptx",
                            "theme": theme,
                            "skip_cover": skip_cover,
                            "include_provenance_slide": include_provenance_slide,
                            **pptx_extras,
                        }
                    )

                await sessions.taint(call, held, extra_asset_labels or None)
                for art_id_in, art_rec in asset_art_inputs:
                    await sessions.record_input(
                        held, art_id_in, str(art_rec["name"]), str(art_rec["name"]), list(art_rec["label_ids"])
                    )
                if resolved_slide_pack is not None:
                    pack_labels_rec = sorted({int(x) for x in (resolved_slide_pack.get("label_ids") or [])})
                    if pack_labels_rec:
                        await core.record_reads(
                            call.claims.task_id,
                            SERVER,
                            [
                                {
                                    "label_id": lid,
                                    "object_ref": f"slide_pack:{resolved_slide_pack.get('pack_id')}@v{resolved_slide_pack.get('version', 1)}",
                                }
                                for lid in pack_labels_rec
                            ],
                        )
                labels = await sessions.sync_reads(call, held)
                created_iso = await _task_created_iso(call)
                snap_key = (
                    f"office_create:{dest}:{hashlib.sha256(raw_blob).hexdigest()}:{fmt}:"
                    f"{skip_cover}:{include_provenance_slide}:{','.join(asset_digests)}"
                )
                prov, cited = await _provenance_for(call, created_iso=created_iso, include_sources=True, snapshot_key=snap_key)
                dlp_blocked: str | None = None
                try:
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "create",
                        params=dict(create_params),
                        provenance=prov,
                    )
                    data: bytes = worker_res["data"]
                    meta_info: dict[str, Any] = _whitelist_worker_meta(worker_res.get("meta"))
                    dlp_blocked = await _run_in_fresh_thread(
                        _verify_and_scan_office_output,
                        data,
                        original_bytes=template_bytes,
                        fmt=fmt,
                        expected_provenance=prov,
                        extra_regex=extra_rx,
                    )
                except (ValueError, OfficeWorkerError) as exc:
                    if is_auto_default_pack and fmt == "pptx" and resolved_slide_pack is not None:
                        # H4: If an auto-default slide pack fails inside the executor (e.g. corrupt template or
                        # oversized logo), fall back cleanly to built-in standalone rendering with a warning!
                        log.warning(
                            "default corporate slide pack %s failed rendering; falling back to built-in theme",
                            resolved_slide_pack.get("pack_id"),
                        )
                        resolved_slide_pack = None
                        is_auto_default_pack = False
                        template_bytes = None
                        if "exceeds maximum Office package size" in str(exc):
                            auto_pack_warnings.append(
                                "default corporate slide pack combined with attached images exceeded the 10 MB presentation size limit; used built-in theme"
                            )
                        else:
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be applied and was skipped; used built-in theme"
                            )
                        try:
                            (
                                fb_extras,
                                _,
                                _,
                                _,
                                asset_input_names,
                                fb_digests,
                            ) = await _resolve_pptx_brand_assets(
                                call,
                                held,
                                template_path=None,
                                template_artifact_id=None,
                                brand=brand,
                                sections=sections,
                                slide_pack_rec=None,
                            )
                            fb_params = {
                                "format": fmt,
                                "title": title,
                                "subtitle": subtitle,
                                "sections": sections,
                                "tables": tables,
                                "template": "office_create_pptx",
                                "theme": theme,
                                "skip_cover": skip_cover,
                                "include_provenance_slide": include_provenance_slide,
                                **fb_extras,
                            }
                            fb_snap = (
                                f"office_create:{dest}:{hashlib.sha256(raw_blob).hexdigest()}:{fmt}:"
                                f"{skip_cover}:{include_provenance_slide}:{','.join(fb_digests)}"
                            )
                            prov, cited = await _provenance_for(
                                call, created_iso=created_iso, include_sources=True, snapshot_key=fb_snap
                            )
                            worker_res = await run_office_in_executor(
                                backend,
                                held.handle,
                                "create",
                                params=fb_params,
                                provenance=prov,
                            )
                            data = worker_res["data"]
                            meta_info = _whitelist_worker_meta(worker_res.get("meta"))
                            dlp_blocked = await _run_in_fresh_thread(
                                _verify_and_scan_office_output,
                                data,
                                original_bytes=None,
                                fmt=fmt,
                                expected_provenance=prov,
                                extra_regex=extra_rx,
                            )
                        except (ValueError, OfficeWorkerError, _AssetLoadError, FileNotFoundError, OSError) as exc2:
                            return await labeled_error(call, labels, f"office create failed: {exc2}")
                    else:
                        return await labeled_error(call, labels, f"office create failed: {exc}")
                if dlp_blocked:
                    return await labeled_error(call, labels, dlp_blocked)

                if auto_pack_warnings:
                    existing_w = list(meta_info.get("warnings") or [])
                    for aw in auto_pack_warnings:
                        if aw not in existing_w:
                            existing_w.append(aw)
                    meta_info["warnings"] = existing_w[:50]

                fname = _name(dest, artifact_name)
                if not fname.lower().endswith(f".{fmt}"):
                    fname = f"{fname}.{fmt}"
                gate_args_create: dict[str, Any] = {
                    "path": dest,
                    "name": fname,
                    "format": fmt,
                    "export_artifact": bool(export_artifact),
                }
                if template_artifact_id:
                    gate_args_create["template_artifact_id"] = template_artifact_id
                elif template_path:
                    gate_args_create["template_path"] = template_path
                elif resolved_slide_pack is not None:
                    gate_args_create["slide_pack"] = str(resolved_slide_pack.get("slug") or resolved_slide_pack.get("pack_id"))
                slide_pack_summary = (
                    {
                        "pack_id": resolved_slide_pack.get("pack_id"),
                        "slug": resolved_slide_pack.get("slug"),
                        "name": resolved_slide_pack.get("name"),
                        "scope": resolved_slide_pack.get("scope"),
                        "version": int(resolved_slide_pack.get("version") or 1),
                    }
                    if resolved_slide_pack is not None
                    else None
                )
                return await _finalize_office_output(
                    call,
                    held,
                    labels,
                    tool_name="office_create",
                    action_label="office creation",
                    data=data,
                    fmt=fmt,
                    dest=dest,
                    fname=fname,
                    extra_rx=extra_rx,
                    created_iso=created_iso,
                    prov=prov,
                    gate_args=gate_args_create,
                    export_artifact=export_artifact,
                    artifact_title=title or fname,
                    parent_artifact_id=None,
                    event_detail={
                        "path": dest,
                        **({"template_used": True} if template_bytes is not None else {}),
                        **({"slide_pack_slug": slide_pack_summary["slug"]} if slide_pack_summary else {}),
                    },
                    ev_title=f"Created {fname} ({meta_info.get('processor')})",
                    ev_code=f"# Extend-HQ Office Create ({meta_info.get('processor')}) -> {dest}",
                    ev_stdout_prefix=f"Created {dest}",
                    ev_inputs_prefix=asset_input_names or None,
                    ev_extra=None,
                    payload_extra={
                        **meta_info,
                        "path": dest,
                        **({"slide_pack_used": slide_pack_summary} if slide_pack_summary else {}),
                    },
                    object_ref=f"office:create:{fname}",
                    cited=cited,
                    pre_scanned=True,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="office_mutate",
        description=(
            "Edit, update, or modify an existing Word document (.docx), Excel workbook (.xlsx/.xlsm/.xlsb/.xls), or PowerPoint "
            "deck/template (.pptx/.potx; mutating a .potx emits a .pptx deck) in /work or by artifact_id using Extend-HQ processors (extend-pages, duke-sheets, "
            "extend-slides). Preserves formatting, recalculates Excel formulas, enforces formula & DLP guards, "
            "updates Conclave provenance, verifies round-trip integrity, and optionally exports as a new artifact.\n"
            "Excel operations (each item in `operations` has `op` and optional `sheet`):\n"
            "- set_cell: {op, sheet?, cell, value, style?}\n"
            "- set_cells: {op, sheet?, cells: {'A1': val, ...}}\n"
            "- append_rows: {op, sheet?, rows: [[...], ...], start_col?}\n"
            "- sort_rows: {op, sheet?, start_row, end_row, sort_by_column: 'B'|2, order?: 'asc'|'desc', start_col?, end_col?}\n"
            "- clear_fill: {op, sheet?, range?: 'A1:P15', cell?: 'A1'} (defaults to full used range)\n"
            "- set_cell_style / set_range_style: {op, sheet?, cell|range, style: {font?, fill?, border?, alignment?, number_format?}} (fill: null or {fill_type:'none'} clears fill)\n"
            "- set_column_width / set_row_height / merge_cells / unmerge_cells / freeze_panes / add_sheet / remove_sheet / rename_sheet / define_name\n"
            "Word operations: replace_text, insert_paragraph, update_paragraph, delete_block, append_section, append_table, update_table_cell, add_tracked_insertion, add_tracked_deletion, add_comment.\n"
            "PowerPoint operations:\n"
            "- replace_text: {op, find, replace, slide_index?, source_id?, include_masters?: bool} (auto-fits text to prevent box overflow; set `include_masters: true` to also replace static text on Slide Masters/Layouts)\n"
            "- update_shape_text: {op, slide_index, source_id?|shape_name?, text?|paragraphs?}\n"
            "- update_table_cell: {op, slide_index, table_index?, row, col, text}\n"
            "- set_speaker_notes: {op, slide_index, notes}\n"
            "- add_slide: {op, heading, layout?, bullets?, text?, metrics?, chart?, table?, columns?, icon_items?, steps?, callout?, image?: {path?|artifact_id?}, insert_at?, theme?, brand?, notes?} (automatically inherits deck theme & Slide Layouts)\n"
            "- duplicate_slide: {op, slide_index, insert_at?, copy_notes?, replacements?, shape_updates?, table_updates?, image_path?|image_artifact_id?, notes?}\n"
            "- replace_image: {op, slide_index, image_path?|image_artifact_id?, shape_name?|source_id?|image_index?}\n"
            "- add_image: {op, slide_index, image_path?|image_artifact_id?, x_in?, y_in?, width_in?, height_in?, fit?, name?}\n"
            "- add_icon: {op, slide_index, icon, x_in?, y_in?, size_in?, color?, badge?, badge_color?, name?} (supports corporate slide pack icons when `slide_pack` is passed or a workspace default pack provides a matching `pack:...` icon)\n"
            "- update_theme: {op, colors?: {...}, heading_font?, body_font?, theme_name?}\n"
            "- delete_slide: {op, slide_index} | reorder_slides: {op, order: [...]}"
        ),
    )
    async def office_mutate(
        operations: list[dict[str, Any]],
        path: str | None = None,
        artifact_id: str | None = None,
        output_path: str | None = None,
        title: str | None = None,
        slide_pack: str | None = None,
        export_artifact: bool = True,
        artifact_name: str | None = None,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_mutate")
            async with sessions.use(call, "office_mutate") as held:
                import base64

                src_bytes, src_name, pre_labels, src_art = await _load_office_input(
                    call, held, path, artifact_id, taint_now=False
                )
                dest = safe_user_path(output_path or (path if path else f"mutated/{posixpath.basename(src_name)}"))
                ctx_labels = await core.label_set(call.claims.task_id)
                src_art_labels = list(src_art["label_ids"]) if src_art else []
                prospective_labels = sorted(set(pre_labels) | set(ctx_labels) | set(src_art_labels))
                if not operations:
                    return await labeled_error(call, prospective_labels, "operations list must not be empty")

                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                raw_ops_blob = json.dumps({"title": title, "operations": operations}, default=str).encode(
                    "utf-8", errors="replace"
                )
                raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_ops_blob, extra_regex=extra_rx)
                if raw_blocked:
                    return await labeled_error(call, prospective_labels, raw_blocked)

                try:
                    await _run_in_fresh_thread(validate_office_input_bounds, src_bytes)
                except ValueError as exc:
                    return await labeled_error(call, prospective_labels, f"office mutate failed: {exc}")

                # Pre-resolve any image assets referenced in PowerPoint mutation ops concurrently with H1 caps,
                # deduplication & M1 IFC tracking.
                op_img_budget: dict[str, Any] = {
                    "total_bytes": 0,
                    "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES,
                    "cache": {},
                }
                op_asset_blobs_b64: dict[str, str] = {}
                resolved_ops: list[dict[str, Any]] = []
                op_extra_labels: list[int] = []
                op_art_inputs: list[tuple[str, dict]] = []
                seen_op_aids: set[str] = set()
                op_input_names: list[str] = []
                op_asset_digests: list[str] = []
                op_img_count = 0
                prospective_set = set(prospective_labels)
                op_img_slots: list[tuple[int, dict[str, Any], tuple[str, str], str | None, str | None]] = []
                unique_op_fetches: dict[tuple[str, str], dict[str, Any]] = {}
                for op_i, raw_op in enumerate(operations):
                    if not isinstance(raw_op, dict):
                        resolved_ops.append(raw_op)
                        continue
                    op_copy = dict(raw_op)
                    # L2: Strip/reject caller-supplied inline image payloads or internal keys so H1 caps cannot be bypassed
                    if any(op_copy.get(k) is not None for k in ("image_b64", "image_bytes")):
                        return await labeled_error(
                            call,
                            sorted(prospective_set),
                            "office mutate failed: pass image_path or image_artifact_id instead of inline image_b64/image_bytes",
                        )
                    op_copy.pop("image_b64", None)
                    op_copy.pop("image_bytes", None)
                    op_copy.pop("image_key", None)
                    op_name = str(op_copy.get("op") or "").strip().lower()
                    img_p = op_copy.pop("image_path", None)
                    img_aid = op_copy.pop("image_artifact_id", None)
                    if img_p is None and img_aid is None and isinstance(op_copy.get("image"), dict):
                        img_spec = op_copy["image"]
                        if img_spec.get("path") or img_spec.get("artifact_id"):
                            img_p = img_spec.get("path")
                            img_aid = img_spec.get("artifact_id")
                    if img_p is None and img_aid is None and op_name in ("replace_image", "add_image") and (
                        op_copy.get("path") or op_copy.get("artifact_id")
                    ):
                        img_p = op_copy.pop("path", None)
                        img_aid = op_copy.pop("artifact_id", None)
                    if img_p or img_aid:
                        op_img_count += 1
                        if op_img_count > MAX_PPTX_IMAGES:
                            return await labeled_error(
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: at most {MAX_PPTX_IMAGES} images may be attached per call",
                            )
                        kind_lbl = f"operation {op_i} image"
                        if bool(img_p) == bool(img_aid):
                            return await labeled_error(
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: {kind_lbl} requires exactly one of path or artifact_id",
                            )
                        if img_p is not None and not isinstance(img_p, str):
                            return await labeled_error(
                                call, sorted(prospective_set), f"office mutate failed: {kind_lbl} path must be a string"
                            )
                        if img_aid is not None and not isinstance(img_aid, str):
                            return await labeled_error(
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: {kind_lbl} artifact_id must be a string",
                            )
                        if img_aid:
                            fkey = ("art", str(img_aid))
                        else:
                            fkey = ("path", safe_user_path(img_p or ""))
                        op_img_slots.append((op_i, op_copy, fkey, img_p, img_aid))
                        if fkey not in unique_op_fetches:
                            unique_op_fetches[fkey] = {
                                "path": fkey[1] if fkey[0] == "path" else None,
                                "art_id": fkey[1] if fkey[0] == "art" else None,
                                "kind_label": kind_lbl,
                            }
                    resolved_ops.append(op_copy)

                # Optional corporate slide pack icon source for PPTX mutations (`add_icon` / `add_slide`)
                mut_pack_rec: dict[str, Any] | None = None
                mut_pack_key: str | None = None
                mut_pack_is_auto = False
                clean_mut_pack = (slide_pack or "").strip()
                if clean_mut_pack and clean_mut_pack.lower() not in ("none", "off", "false"):
                    try:
                        mut_pack_rec = await _resolve_slide_pack_for_call(call, ref=clean_mut_pack)
                    except ValueError as exc:
                        return await labeled_error(call, sorted(prospective_set), f"office mutate failed: {exc}")
                    if mut_pack_rec is None:
                        return await labeled_error(
                            call,
                            sorted(prospective_set),
                            "office mutate failed: that corporate slide pack isn't available here",
                        )
                elif any(
                    isinstance(ro, dict)
                    and str(ro.get("op") or "").strip().lower() in ("add_icon", "add_slide")
                    and (
                        str(ro.get("icon") or "").strip().lower().startswith(("pack:", "corp:", "brand:", "template:"))
                        or (
                            isinstance(ro.get("callout"), dict)
                            and str(ro["callout"].get("icon") or "")
                            .strip()
                            .lower()
                            .startswith(("pack:", "corp:", "brand:", "template:"))
                        )
                        or any(
                            isinstance(it, dict)
                            and str(it.get("icon") or "").strip().lower().startswith(("pack:", "corp:", "brand:", "template:"))
                            for key in ("metrics", "columns", "icon_items", "steps")
                            for it in (ro.get(key) or [] if isinstance(ro.get(key), list) else [])
                        )
                    )
                    for ro in operations
                ):
                    try:
                        mut_pack_rec = await _resolve_slide_pack_for_call(call, ref=None)
                        mut_pack_is_auto = mut_pack_rec is not None
                    except ValueError:
                        mut_pack_rec = None

                # Pre-check declared artifact sizes and local file stat sizes against aggregate budget BEFORE
                # fetching operation images in parallel, and cap concurrent fetches to Semaphore(4) for 512Mi pods.
                op_fetched: dict[tuple[str, str], Any] = {}
                mp_result: Any = None
                has_mp_fetch = mut_pack_rec is not None and bool(mut_pack_rec.get("template_uri"))
                if unique_op_fetches or has_mp_fetch:
                    op_art_meta: dict[tuple[str, str], dict | None] = {}
                    op_art_fkeys = [k for k, v in unique_op_fetches.items() if v["art_id"]]
                    if op_art_fkeys:
                        msem = asyncio.Semaphore(4)

                        async def _lookup_op_art(fkey: tuple[str, str], aid: str) -> tuple[tuple[str, str], Any]:
                            async with msem:
                                try:
                                    return fkey, await loadable(call, aid)
                                except Exception as exc:  # noqa: BLE001
                                    return fkey, exc

                        for fkey, mres in await asyncio.gather(
                            *(_lookup_op_art(k, str(unique_op_fetches[k]["art_id"])) for k in op_art_fkeys)
                        ):
                            if isinstance(mres, Exception):
                                op_fetched[fkey] = mres
                            elif not mres:
                                op_fetched[fkey] = FileNotFoundError(
                                    f"{unique_op_fetches[fkey]['kind_label']} artifact isn't available here"
                                )
                            else:
                                op_art_meta[fkey] = mres

                    pre_op_bytes = 0
                    for fkey, spec in unique_op_fetches.items():
                        if fkey in op_fetched:
                            continue
                        if spec["art_id"]:
                            art_m = op_art_meta.get(fkey)
                            decl = art_m.get("size_bytes") if isinstance(art_m, dict) else None
                            if isinstance(decl, int) and decl >= 0:
                                if decl > 5_000_000:
                                    op_fetched[fkey] = ValueError(
                                        f"{spec['kind_label']} exceeds maximum size (5000000 bytes)"
                                    )
                                    continue
                                pre_op_bytes += decl
                        elif spec["path"]:
                            st_sz = _stat_local_sandbox_file(held, spec["path"])
                            if st_sz is not None:
                                if st_sz > 5_000_000:
                                    op_fetched[fkey] = ValueError(
                                        f"{spec['kind_label']} exceeds maximum size (5000000 bytes)"
                                    )
                                    continue
                                pre_op_bytes += st_sz

                    if pre_op_bytes > op_img_budget["max_total_bytes"]:
                        return await labeled_error(
                            call,
                            sorted(prospective_set),
                            f"office mutate failed: total attached assets exceed maximum aggregate size ({op_img_budget['max_total_bytes']} bytes)",
                        )

                    mut_sem = asyncio.Semaphore(4)
                    op_running_bytes = 0

                    async def _fetch_op_img(fkey: tuple[str, str], spec: dict[str, Any]) -> tuple[tuple[str, str], Any]:
                        nonlocal op_running_bytes
                        async with mut_sem:
                            remaining = op_img_budget["max_total_bytes"] - op_running_bytes
                            if remaining <= 0:
                                return fkey, ValueError(
                                    f"total attached assets exceed maximum aggregate size ({op_img_budget['max_total_bytes']} bytes)"
                                )
                            eff_max = min(5_000_000, remaining)
                            try:
                                res = await _fetch_optional_asset_raw(
                                    call,
                                    held,
                                    path=spec["path"],
                                    artifact_id=spec["art_id"],
                                    max_bytes=eff_max,
                                    kind_label=spec["kind_label"],
                                    preloaded_art=op_art_meta.get(fkey),
                                )
                                op_running_bytes += len(res[0])
                                return fkey, res
                            except Exception as exc:  # noqa: BLE001
                                return fkey, exc

                    async def _fetch_mut_pack() -> Any:
                        assert mut_pack_rec is not None
                        async with mut_sem:
                            try:
                                return await _fetch_slide_pack_blob_raw(
                                    str(mut_pack_rec["template_uri"]),
                                    max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
                                    kind_label="corporate slide pack template",
                                )
                            except Exception as exc:  # noqa: BLE001
                                return exc

                    pending_op = [(k, v) for k, v in unique_op_fetches.items() if k not in op_fetched]
                    img_coros = [_fetch_op_img(k, v) for k, v in pending_op]
                    if has_mp_fetch:
                        all_res = await asyncio.gather(*img_coros, _fetch_mut_pack())
                        mp_result = all_res[-1]
                        for fkey, res in all_res[:-1]:
                            op_fetched[fkey] = res
                    elif img_coros:
                        for fkey, res in await asyncio.gather(*img_coros):
                            op_fetched[fkey] = res

                # Track labels of any fetched image artifacts upfront for M1 IFC error paths.
                for _, _, fkey, _, img_aid in op_img_slots:
                    res = op_fetched.get(fkey)
                    if not isinstance(res, Exception) and res is not None:
                        _, _, ilabels, _ = res
                        prospective_set.update(ilabels)

                # Apply budgets, dedup keys, and digests in exact operation order.
                for op_i, op_copy, fkey, _, img_aid in op_img_slots:
                    res = op_fetched[fkey]
                    if isinstance(res, Exception):
                        if isinstance(res, (FileNotFoundError, ValueError)):
                            return await labeled_error(call, sorted(prospective_set), f"office mutate failed: {res}")
                        raise res
                    ib, iname, ilabels, iart = res
                    ccache = op_img_budget["cache"]
                    if fkey in ccache:
                        ikey = ccache[fkey]
                    else:
                        if op_img_budget["total_bytes"] + len(ib) > op_img_budget["max_total_bytes"]:
                            return await labeled_error(
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: total attached assets exceed maximum aggregate size ({op_img_budget['max_total_bytes']} bytes)",
                            )
                        op_img_budget["total_bytes"] += len(ib)
                        ikey = f"b{len(ccache)}"
                        ccache[fkey] = ikey
                    if ikey not in op_asset_blobs_b64:
                        op_asset_blobs_b64[ikey] = base64.b64encode(ib).decode("ascii")
                    op_copy["image_key"] = ikey
                    op_extra_labels.extend(ilabels)
                    prospective_set.update(ilabels)
                    if iart and img_aid and str(img_aid) not in seen_op_aids:
                        seen_op_aids.add(str(img_aid))
                        op_art_inputs.append((str(img_aid), iart))
                    if iname not in op_input_names:
                        op_input_names.append(iname)
                    op_asset_digests.append(f"op{op_i}:{hashlib.sha256(ib).hexdigest()[:16]}")

                if has_mp_fetch and mut_pack_rec is not None:
                    try:
                        if isinstance(mp_result, Exception):
                            raise mp_result
                        mp_bytes: bytes = mp_result
                        # Low 5: validate auto-loaded pack archive upfront so a corrupt default pack skips cleanly!
                        await _run_in_fresh_thread(validate_office_input_bounds, mp_bytes)
                        mp_key = "pk0"
                    except (FileNotFoundError, OSError, ValueError) as exc:
                        if mut_pack_is_auto:
                            mut_pack_rec = None
                            mp_bytes = b""
                            mp_key = ""
                        else:
                            return await labeled_error(call, sorted(prospective_set), f"office mutate failed: {exc}")
                    if mut_pack_rec is not None and mp_key:
                        op_asset_blobs_b64[mp_key] = base64.b64encode(mp_bytes).decode("ascii")
                        mut_pack_key = mp_key
                        mp_labels = [int(x) for x in (mut_pack_rec.get("label_ids") or [])]
                        op_extra_labels.extend(mp_labels)
                        prospective_set.update(mp_labels)
                        op_input_names.append(f"slide_pack:{mut_pack_rec.get('slug')}")
                        op_asset_digests.append(
                            f"pack:{mut_pack_rec.get('pack_id')}:v{mut_pack_rec.get('version', 1)}:{hashlib.sha256(mp_bytes).hexdigest()[:16]}"
                        )

                # Permanently record session taint & inputs BEFORE streaming labeled bytes into the live sandbox.
                all_new_labels = sorted(set(src_art_labels) | set(op_extra_labels))
                await sessions.taint(call, held, all_new_labels or None)
                if src_art and artifact_id:
                    await sessions.record_input(
                        held, artifact_id, str(src_art["name"]), str(src_art["name"]), src_art_labels
                    )
                for art_id_in, art_rec in op_art_inputs:
                    await sessions.record_input(
                        held, art_id_in, str(art_rec["name"]), str(art_rec["name"]), list(art_rec["label_ids"])
                    )
                if mut_pack_rec is not None:
                    mp_labels_rec = sorted({int(x) for x in (mut_pack_rec.get("label_ids") or [])})
                    if mp_labels_rec:
                        await core.record_reads(
                            call.claims.task_id,
                            SERVER,
                            [
                                {
                                    "label_id": lid,
                                    "object_ref": f"slide_pack:{mut_pack_rec.get('pack_id')}@v{mut_pack_rec.get('version', 1)}",
                                }
                                for lid in mp_labels_rec
                            ],
                        )
                labels = await sessions.sync_reads(call, held)

                created_iso = await _task_created_iso(call)
                src_sha = hashlib.sha256(src_bytes).hexdigest()[:24]
                snap_key = (
                    f"office_mutate:{src_name}:{src_sha}:{dest}:{hashlib.sha256(raw_ops_blob).hexdigest()}:"
                    f"{','.join(op_asset_digests)}"
                )
                prov, cited = await _provenance_for(call, created_iso=created_iso, include_sources=True, snapshot_key=snap_key)
                mutate_params: dict[str, Any] = {
                    "filename": src_name,
                    "operations": resolved_ops,
                    "title": title,
                    **({"asset_blobs_b64": op_asset_blobs_b64} if op_asset_blobs_b64 else {}),
                    **({"pack_template_key": mut_pack_key} if mut_pack_key else {}),
                }
                try:
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "mutate",
                        data=src_bytes,
                        params=dict(mutate_params),
                        provenance=prov,
                    )
                    out_bytes: bytes = worker_res["data"]
                    meta_info: dict[str, Any] = _whitelist_worker_meta(worker_res.get("meta"))
                    fmt: str = str(worker_res["format"]).lower()
                    if fmt not in ("docx", "xlsx", "pptx"):
                        raise ValueError("unsupported Office format")
                    dlp_blocked = await _run_in_fresh_thread(
                        _verify_and_scan_office_output,
                        out_bytes,
                        original_bytes=src_bytes,
                        fmt=fmt,
                        expected_provenance=prov,
                        extra_regex=extra_rx,
                    )
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"office mutate failed: {exc}")
                if dlp_blocked:
                    return await labeled_error(call, labels, dlp_blocked)

                if not dest.lower().endswith(f".{fmt}"):
                    dest = f"{posixpath.splitext(dest)[0]}.{fmt}"
                fname = _name(dest, artifact_name)
                if not fname.lower().endswith(f".{fmt}"):
                    fname = f"{fname}.{fmt}"
                gate_args: dict[str, Any] = {
                    "source": src_name,
                    "output_path": dest,
                    "name": fname,
                    "format": fmt,
                    "export_artifact": bool(export_artifact),
                    "operation_count": len(operations),
                }
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                return await _finalize_office_output(
                    call,
                    held,
                    labels,
                    tool_name="office_mutate",
                    action_label="office mutation",
                    data=out_bytes,
                    fmt=fmt,
                    dest=dest,
                    fname=fname,
                    extra_rx=extra_rx,
                    created_iso=created_iso,
                    prov=prov,
                    gate_args=gate_args,
                    export_artifact=export_artifact,
                    artifact_title=None,
                    parent_artifact_id=artifact_id or None,
                    event_detail={"source": src_name, "output_path": dest, "operations": len(operations)},
                    ev_title=f"Mutated {fname} ({meta_info.get('processor')})",
                    ev_code=f"# Extend-HQ Office Mutate ({meta_info.get('processor')}) {src_name} -> {dest}\n# {len(operations)} operation(s)",
                    ev_stdout_prefix=f"Mutated {dest}",
                    ev_inputs_prefix=[src_name, *op_input_names],
                    ev_extra=None,
                    payload_extra={**meta_info, "source": src_name, "output_path": dest},
                    object_ref=f"office:mutate:{fname}",
                    cited=cited,
                    pre_scanned=True,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except (FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="render_deliverable",
        description=(
            "Generate a board-ready deliverable (.docx Word memo via extend-pages, .xlsx financial model with live "
            "evaluated Excel formulas via DukeSheets, corporate-branded .pptx IC deck with template inheritance, Brand Kits, "
            "vector icons, logos, KPI cards, high-DPI charts, styled tables & callouts via extend-slides, or .pdf IC memo) "
            "carrying embedded Conclave provenance, and export it as an artifact.\n"
            "For XLSX `tables`: `{name?, columns: [...], rows: [[...]], total_row?: bool}`; `total_row` (off by default) adds a "
            "Total row. Give percentages as fractions (0.25) under a header with '%'.\n"
            "For PPTX, pass `template_artifact_id`/`template_path` (corporate `.pptx`/`.potx`), `theme` (preset or Brand Kit dict), "
            "`brand` (colors, fonts, logos, footer), and `sections`: `{heading, kicker?, subtitle?, layout?, clone_slide?, metrics?, "
            "chart?, table?, columns?, icon_items?, steps?, image?, bullets?, text?, callout?, notes?}`."
        ),
    )
    async def render_deliverable(
        format: Literal["docx", "xlsx", "pptx", "pdf"],
        title: str,
        subtitle: str = "",
        template: Literal["financial_model", "ic_memo"] = "financial_model",
        sections: list[dict[str, Any]] | None = None,
        tables: list[dict[str, Any]] | None = None,
        assumptions: list[dict[str, Any]] | None = None,
        theme: str | dict[str, Any] = "institutional",
        brand: dict[str, Any] | None = None,
        template_path: str | None = None,
        template_artifact_id: str | None = None,
        slide_pack: str | None = None,
        use_default_slide_pack: bool = True,
        skip_cover: bool = False,
        include_provenance_slide: bool = False,
        filename: str | None = None,
    ) -> CallToolResult:
        try:
            call = await guard.check("render_deliverable")
            async with sessions.use(call, "render_deliverable") as held:
                fmt = format.lower().strip()
                if fmt not in ("docx", "xlsx", "pptx", "pdf"):
                    return text_result("unsupported deliverable format; choose docx, xlsx, pptx, or pdf", is_error=True)

                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                raw_input_blob = json.dumps(
                    {
                        "title": title,
                        "subtitle": subtitle,
                        "sections": sections or [],
                        "tables": tables or [],
                        "assumptions": assumptions or [],
                        "theme": theme,
                        "brand": brand or {},
                    },
                    default=str,
                ).encode("utf-8", errors="replace")
                raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_input_blob, extra_regex=extra_rx)
                if raw_blocked:
                    return text_result(raw_blocked, is_error=True)

                default_name = f"{_name(title.lower().replace(' ', '-'), None)}.{fmt}"
                fname = _name(filename or default_name, None)
                if not fname.lower().endswith(f".{fmt}"):
                    fname = f"{fname}.{fmt}"

                pptx_extras: dict[str, Any] = {}
                template_bytes: bytes | None = None
                extra_asset_labels: list[int] = []
                asset_art_inputs: list[tuple[str, dict]] = []
                asset_input_names: list[str] = []
                asset_digests: list[str] = []
                resolved_slide_pack: dict[str, Any] | None = None
                is_auto_default_pack = False
                auto_pack_warnings: list[str] = []
                if fmt == "pptx":
                    # v2 M4: Wire slide_pack & use_default_slide_pack cleanly into render_deliverable (matching office_create!)
                    clean_pack_ref = (slide_pack or "").strip()
                    explicit_opt_out = clean_pack_ref.lower() in ("none", "off", "false")
                    if clean_pack_ref and not explicit_opt_out:
                        if template_path or template_artifact_id:
                            return text_result(
                                "deliverable render failed: specify either slide_pack or template_path/template_artifact_id, not both",
                                is_error=True,
                            )
                        try:
                            resolved_slide_pack = await _resolve_slide_pack_for_call(call, ref=clean_pack_ref)
                        except ValueError as exc:
                            return text_result(f"deliverable render failed: {exc}", is_error=True)
                        if resolved_slide_pack is None:
                            return text_result(
                                "deliverable render failed: that corporate slide pack isn't available here",
                                is_error=True,
                            )
                    elif (
                        not template_path
                        and not template_artifact_id
                        and use_default_slide_pack
                        and not explicit_opt_out
                        and isinstance(theme, str)
                        and theme.strip().lower() == "institutional"
                        and not (isinstance(brand, dict) and brand.get("colors"))
                    ):
                        try:
                            resolved_slide_pack = await _resolve_slide_pack_for_call(call, ref=None)
                            is_auto_default_pack = resolved_slide_pack is not None
                        except ValueError:
                            log.warning("default corporate slide pack lookup failed in render_deliverable; falling back")
                            resolved_slide_pack = None
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be resolved; used built-in theme"
                            )

                    try:
                        (
                            pptx_extras,
                            template_bytes,
                            extra_asset_labels,
                            asset_art_inputs,
                            asset_input_names,
                            asset_digests,
                        ) = await _resolve_pptx_brand_assets(
                            call,
                            held,
                            template_path=template_path,
                            template_artifact_id=template_artifact_id,
                            brand=brand,
                            sections=sections,
                            slide_pack_rec=resolved_slide_pack,
                        )
                    except (_AssetLoadError, FileNotFoundError, OSError, ValueError) as exc:
                        if is_auto_default_pack and resolved_slide_pack is not None:
                            log.warning(
                                "default corporate slide pack %s failed asset loading in render_deliverable; falling back",
                                resolved_slide_pack.get("pack_id"),
                            )
                            resolved_slide_pack = None
                            is_auto_default_pack = False
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be loaded and was skipped; used built-in theme"
                            )
                            try:
                                (
                                    pptx_extras,
                                    template_bytes,
                                    extra_asset_labels,
                                    asset_art_inputs,
                                    asset_input_names,
                                    asset_digests,
                                ) = await _resolve_pptx_brand_assets(
                                    call,
                                    held,
                                    template_path=None,
                                    template_artifact_id=None,
                                    brand=brand,
                                    sections=sections,
                                    slide_pack_rec=None,
                                )
                            except _AssetLoadError as exc2:
                                await sessions.taint(call, held, exc2.labels or None)
                                for art_id_in, art_rec in exc2.art_inputs:
                                    await sessions.record_input(
                                        held, art_id_in, str(art_rec["name"]), str(art_rec["name"]), list(art_rec["label_ids"])
                                    )
                                err_labels = await sessions.sync_reads(call, held)
                                return await labeled_error(call, err_labels, f"deliverable render failed: {exc2}")
                            except (FileNotFoundError, ValueError) as exc2:
                                return text_result(f"deliverable render failed: {exc2}", is_error=True)
                        elif isinstance(exc, _AssetLoadError):
                            await sessions.taint(call, held, exc.labels or None)
                            for art_id_in, art_rec in exc.art_inputs:
                                await sessions.record_input(
                                    held, art_id_in, str(art_rec["name"]), str(art_rec["name"]), list(art_rec["label_ids"])
                                )
                            err_labels = await sessions.sync_reads(call, held)
                            return await labeled_error(call, err_labels, f"deliverable render failed: {exc}")
                        elif isinstance(exc, OSError) and (exc.errno is not None or exc.filename is not None):
                            return text_result("deliverable render failed: attached asset could not be read", is_error=True)
                        else:
                            return text_result(f"deliverable render failed: {exc}", is_error=True)

                async def _build_bytes(
                    prov_obj: DeliverableProvenance,
                    extras_override: dict[str, Any] | None = None,
                    orig_tpl_override: bytes | None = None,
                    use_orig_override: bool = False,
                ) -> tuple[bytes, dict[str, Any], str | None]:
                    if fmt == "pdf":
                        pdf_b = await asyncio.to_thread(
                            build_ic_memo_pdf,
                            title=title,
                            subtitle=subtitle,
                            sections=sections,
                            tables=tables,
                            provenance=prov_obj,
                        )
                        return pdf_b, {}, None
                    w_params: dict[str, Any] = {"format": fmt, "title": title, "subtitle": subtitle}
                    if fmt == "docx":
                        w_params.update({"sections": sections, "tables": tables, "template": "ic_memo_docx"})
                    elif fmt == "xlsx":
                        w_params.update({"tables": tables, "assumptions": assumptions, "template": "financial_model_xlsx"})
                    else:
                        w_params.update(
                            {
                                "sections": sections,
                                "tables": tables,
                                "template": "ic_memo_pptx",
                                "theme": theme,
                                "skip_cover": skip_cover,
                                "include_provenance_slide": include_provenance_slide,
                                **(extras_override if extras_override is not None else pptx_extras),
                            }
                        )
                    res = await run_office_in_executor(backend, held.handle, "create", params=w_params, provenance=prov_obj)
                    out_b: bytes = res["data"]
                    out_meta: dict[str, Any] = _whitelist_worker_meta(res.get("meta"))
                    blk = await _run_in_fresh_thread(
                        _verify_and_scan_office_output,
                        out_b,
                        original_bytes=orig_tpl_override if use_orig_override else template_bytes,
                        fmt=fmt,
                        expected_provenance=prov_obj,
                        extra_regex=extra_rx,
                    )
                    return out_b, out_meta, blk

                await sessions.taint(call, held, extra_asset_labels or None)
                for art_id_in, art_rec in asset_art_inputs:
                    await sessions.record_input(
                        held, art_id_in, str(art_rec["name"]), str(art_rec["name"]), list(art_rec["label_ids"])
                    )
                if resolved_slide_pack is not None:
                    pack_labels_rec = sorted({int(x) for x in (resolved_slide_pack.get("label_ids") or [])})
                    if pack_labels_rec:
                        await core.record_reads(
                            call.claims.task_id,
                            SERVER,
                            [
                                {
                                    "label_id": lid,
                                    "object_ref": f"slide_pack:{resolved_slide_pack.get('pack_id')}@v{resolved_slide_pack.get('version', 1)}",
                                }
                                for lid in pack_labels_rec
                            ],
                        )
                labels = await sessions.sync_reads(call, held)
                created_iso = await _task_created_iso(call)
                snap_key = (
                    f"render_deliverable:{fname}:{fmt}:{template}:{skip_cover}:{include_provenance_slide}:"
                    f"{hashlib.sha256(raw_input_blob).hexdigest()}:{','.join(asset_digests)}"
                )
                prov, cited = await _provenance_for(call, created_iso=created_iso, include_sources=True, snapshot_key=snap_key)
                render_meta: dict[str, Any] = {}
                dlp_blocked_rd: str | None = None
                try:
                    data, render_meta, dlp_blocked_rd = await _build_bytes(prov)
                except (ValueError, OfficeWorkerError) as exc:
                    if is_auto_default_pack and fmt == "pptx" and resolved_slide_pack is not None:
                        log.warning(
                            "default corporate slide pack %s failed rendering in render_deliverable; falling back",
                            resolved_slide_pack.get("pack_id"),
                        )
                        resolved_slide_pack = None
                        is_auto_default_pack = False
                        template_bytes = None
                        if "exceeds maximum Office package size" in str(exc):
                            auto_pack_warnings.append(
                                "default corporate slide pack combined with attached images exceeded the 10 MB presentation size limit; used built-in theme"
                            )
                        else:
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be applied and was skipped; used built-in theme"
                            )
                        try:
                            fb_extras, _, _, _, asset_input_names, fb_digests = await _resolve_pptx_brand_assets(
                                call,
                                held,
                                template_path=None,
                                template_artifact_id=None,
                                brand=brand,
                                sections=sections,
                                slide_pack_rec=None,
                            )
                            fb_snap = (
                                f"render_deliverable:{fname}:{fmt}:{template}:{skip_cover}:{include_provenance_slide}:"
                                f"{hashlib.sha256(raw_input_blob).hexdigest()}:{','.join(fb_digests)}"
                            )
                            prov, cited = await _provenance_for(
                                call, created_iso=created_iso, include_sources=True, snapshot_key=fb_snap
                            )
                            data, render_meta, dlp_blocked_rd = await _build_bytes(
                                prov, extras_override=fb_extras, orig_tpl_override=None, use_orig_override=True
                            )
                        except (ValueError, OfficeWorkerError, _AssetLoadError, FileNotFoundError, OSError) as exc2:
                            return await labeled_error(call, labels, f"deliverable render failed: {exc2}")
                    else:
                        return await labeled_error(call, labels, f"deliverable render failed: {exc}")
                if dlp_blocked_rd:
                    return await labeled_error(call, labels, dlp_blocked_rd)

                if auto_pack_warnings:
                    existing_rw = list(render_meta.get("warnings") or [])
                    for aw in auto_pack_warnings:
                        if aw not in existing_rw:
                            existing_rw.append(aw)
                    render_meta["warnings"] = existing_rw[:50]

                slide_pack_summary_rd = (
                    {
                        "pack_id": resolved_slide_pack.get("pack_id"),
                        "slug": resolved_slide_pack.get("slug"),
                        "name": resolved_slide_pack.get("name"),
                        "scope": resolved_slide_pack.get("scope"),
                        "version": int(resolved_slide_pack.get("version") or 1),
                    }
                    if resolved_slide_pack is not None
                    else None
                )
                dest_rel = safe_user_path(f"deliverables/{fname}")
                return await _finalize_office_output(
                    call,
                    held,
                    labels,
                    tool_name="render_deliverable",
                    action_label="deliverable",
                    data=data,
                    fmt=fmt,
                    dest=dest_rel,
                    fname=fname,
                    extra_rx=extra_rx,
                    created_iso=created_iso,
                    prov=prov,
                    gate_args={
                        "path": f"deliverables/{fname}",
                        "name": fname,
                        "format": fmt,
                        "template": template,
                        "export_artifact": True,
                        **({"template_artifact_id": template_artifact_id} if template_artifact_id else {}),
                        **({"slide_pack": str(slide_pack_summary_rd["slug"])} if slide_pack_summary_rd else {}),
                    },
                    export_artifact=True,
                    artifact_title=title or fname,
                    parent_artifact_id=None,
                    event_detail={
                        "name": fname,
                        "template": template,
                        **({"slide_pack_slug": slide_pack_summary_rd["slug"]} if slide_pack_summary_rd else {}),
                    },
                    ev_title=f"Deliverable {fname} ({fmt.upper()})",
                    ev_code=f"# Conclave Deliverable Generator ({template} -> {fname})\n# Embedded watermark: {prov.watermark}",
                    ev_stdout_prefix=f"Generated {fname}",
                    ev_inputs_prefix=asset_input_names or None,
                    ev_extra={"template": template},
                    payload_extra={
                        **render_meta,
                        **({"slide_pack_used": slide_pack_summary_rd} if slide_pack_summary_rd else {}),
                    },
                    object_ref=f"deliverable:{fname}",
                    cited=cited,
                    pre_scanned=(fmt != "pdf"),
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="reset",
        description=(
            "Start fresh: wipe this conversation's running Python, variables, and working files. "
            "The next step will start in a clean sandbox."
        ),
    )
    async def reset() -> CallToolResult:
        try:
            call = await guard.check("reset")
            had = await sessions.reset(call, reason="reset")
        except PermissionError as exc:
            return refused(exc)
        if had:
            await store.event(
                had.get("sandbox_id"),
                had["session_id"],
                call.claims.task_id,
                "reset",
                {},
                root_task_id=call.claims.root_task,
            )
        return text_result(
            json.dumps(
                {
                    "reset": True,
                    "had_session": bool(had),
                    "message": "Python session cleared; the next step will start fresh.",
                }
            )
        )

    @server.tool(name="release", description="Shut this conversation's sandbox session down. Unsaved files are lost; snapshot or export first.")
    async def release() -> CallToolResult:
        try:
            call = await guard.check("release")
            had = await sessions.reset(call, reason="release")
        except PermissionError as exc:
            return refused(exc)
        if not had:
            return text_result(json.dumps({"released": False, "reason": "no sandbox"}))
        await store.event(
            had.get("sandbox_id"),
            had["session_id"],
            call.claims.task_id,
            "release",
            {},
            root_task_id=call.claims.root_task,
        )
        return text_result(
            json.dumps({"released": True, "session_id": had["session_id"], "sandbox_id": had.get("sandbox_id")})
        )

    return server


def http_app(server, *, upkeep: bool = True):
    """Wrap the Streamable HTTP app so periodic clean-up and warm-pool refill run with the server."""
    app = kit_http_app(server)
    mgr: SessionManager | None = getattr(server, "_sessions", None)
    if not upkeep or mgr is None:
        return app
    inner = app.router.lifespan_context

    @asynccontextmanager
    async def lifespan(starlette_app):
        async with inner(starlette_app) as state:
            hb_task = asyncio.create_task(mgr.heartbeat_loop())
            upkeep_task = asyncio.create_task(mgr.upkeep_loop())
            try:
                yield state
            finally:
                for task in (hb_task, upkeep_task):
                    task.cancel()
                for task in (hb_task, upkeep_task):
                    with contextlib.suppress(asyncio.CancelledError):
                        await task
                await mgr.shutdown()

    app.router.lifespan_context = lifespan
    return app


def main() -> None:
    disable_process_dumpable()
    uvicorn.run(
        http_app(create()),
        host=os.environ.get("HOST", "127.0.0.1"),
        port=int(os.environ.get("PORT", "8301")),
        log_config=None,
    )
