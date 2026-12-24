"""Sandbox MCP server: one persistent Python session per conversation, with label tracking on everything that comes out.

One session per chat, room thread, or background run, backed by a clean sandbox on demand. The sandbox holds no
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
import hashlib
import html
import io
import json
import lzma
import mimetypes
import os
import posixpath
import re
import tarfile
import time
import uuid
import zipfile
import zlib
from contextlib import asynccontextmanager
from datetime import UTC, datetime
from typing import Any, Literal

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
from mcp.types import CallToolResult, TextContent

from .backends import Backend, SandboxPathError, backend_from_env, safe_user_path
from .config import Limits
from .deliverables import (
    DeliverableProvenance,
    build_ic_memo_pdf,
)
from .office import (
    MAX_ARCHIVE_ENTRIES,
    MAX_ARCHIVE_ENTRY_BYTES,
    MAX_ARCHIVE_RATIO,
    MAX_ARCHIVE_TOTAL_BYTES,
    MAX_INSPECT_JSON_BYTES,
    MAX_OFFICE_INPUT_BYTES,
    validate_office_input_bounds,
    verify_office_output_invariants,
)
from .office_worker import OfficeWorkerError, disable_process_dumpable, run_office_in_executor
from .sessions import SaveReport, SessionBusy, SessionLease, SessionManager
from .snapshots import SnapshotStore
from .store import SandboxStore

SERVER = "sandbox"
TEMPLATES = {"python"}
MAX_TIMEOUT = 900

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
            if re.search(extra.encode(), data):
                return "export refused: content matched blocked export policy"
        except re.error:
            return "export refused: invalid platform export deny policy"
    return None


_XML_ENC_RE = re.compile(rb'encoding\s*=\s*["\']([A-Za-z0-9._-]+)["\']', re.IGNORECASE)
MAX_ZIP_SCAN_DEPTH = 4
_SCAN_CHUNK_BYTES = 262_144
_SCAN_OVERLAP_BYTES = 4_096


def _is_zip_bytes(data: bytes) -> bool:
    """Detect ZIP/OOXML archives even with prepended garbage bytes (SFX/prefix bypass, N3)."""
    if len(data) < 22:
        return False
    return data[:4] == b"PK\x03\x04" or zipfile.is_zipfile(io.BytesIO(data))


def _scan_text_stream_xml_stripped(text_chunks_iter, *, extra_regex: str = "") -> str | None:
    """Stream-scan non-overlapping decoded chunks across THREE views using carry-only overlap:
    1. Raw / HTML-entity-decoded stream
    2. Classic simple non-quote `<...>` tag stripper (prevents regression on prose like `EBITDA < 5 isn't met`)
    3. Quote- & comment-aware tag stripper (catches keys split across `<b title=">">` and `<!-- > -->`, L16)."""
    simple_in_tag = False
    simple_carry = ""
    in_tag = False
    in_comment = False
    in_quote = ""
    raw_carry = ""
    tag_carry = ""
    for text_chunk in text_chunks_iter:
        if not text_chunk:
            continue
        # 1. Scan raw/entity-decoded stream with carry-only overlap
        raw_window = raw_carry + text_chunk
        scan_raw = html.unescape(raw_window) if "&" in raw_window else raw_window
        blocked = _scan_export(scan_raw.encode("utf-8", errors="ignore"), extra_regex=extra_regex)
        if blocked:
            return blocked
        raw_carry = text_chunk[-_SCAN_OVERLAP_BYTES:]

        # 2. Classic non-quote tag stripper (strictly preserves HEAD behavior on ordinary '<' + apostrophes)
        s_parts: list[str] = []
        s_pos = 0
        n = len(text_chunk)
        while s_pos < n:
            if simple_in_tag:
                gt = text_chunk.find(">", s_pos)
                if gt == -1:
                    s_pos = n
                else:
                    simple_in_tag = False
                    s_pos = gt + 1
            else:
                lt = text_chunk.find("<", s_pos)
                if lt == -1:
                    s_parts.append(text_chunk[s_pos:])
                    s_pos = n
                else:
                    if lt > s_pos:
                        s_parts.append(text_chunk[s_pos:lt])
                    simple_in_tag = True
                    s_pos = lt + 1
        if s_parts:
            s_plain = simple_carry + "".join(s_parts)
            s_unesc = html.unescape(s_plain) if "&" in s_plain else s_plain
            blocked = _scan_export(s_unesc.encode("utf-8", errors="ignore"), extra_regex=extra_regex)
            if blocked:
                return blocked
            simple_carry = s_plain[-_SCAN_OVERLAP_BYTES:]

        # 3. Quote- & comment-aware tag stripper (only enters tag mode on valid tag/comment openers!)
        out_parts: list[str] = []
        pos = 0
        while pos < n:
            if in_comment:
                end_c = text_chunk.find("-->", pos)
                if end_c == -1:
                    pos = n
                else:
                    in_comment = False
                    pos = end_c + 3
            elif in_tag:
                ch = text_chunk[pos]
                if in_quote:
                    if ch == in_quote:
                        in_quote = ""
                    pos += 1
                elif ch in ('"', "'"):
                    in_quote = ch
                    pos += 1
                elif ch == ">":
                    in_tag = False
                    pos += 1
                else:
                    pos += 1
            else:
                lt = text_chunk.find("<", pos)
                if lt == -1:
                    out_parts.append(text_chunk[pos:])
                    pos = n
                else:
                    if lt > pos:
                        out_parts.append(text_chunk[pos:lt])
                    if text_chunk.startswith("<!--", lt):
                        in_comment = True
                        pos = lt + 4
                    elif lt + 1 < n and (text_chunk[lt + 1].isalpha() or text_chunk[lt + 1] in ("/", "?", "!")):
                        in_tag = True
                        in_quote = ""
                        pos = lt + 1
                    else:
                        out_parts.append("<")
                        pos = lt + 1
        if out_parts:
            plain = tag_carry + "".join(out_parts)
            unesc = html.unescape(plain) if "&" in plain else plain
            blocked = _scan_export(unesc.encode("utf-8", errors="ignore"), extra_regex=extra_regex)
            if blocked:
                return blocked
            tag_carry = plain[-_SCAN_OVERLAP_BYTES:]
    return None


def _iter_decoded_chunks(data: bytes, encoding: str, *, byte_offset: int = 0):
    """Yield strictly NON-OVERLAPPING decoded chunks (chunk-boundary stitching is handled by `carry` alone!)."""
    step = _SCAN_CHUNK_BYTES
    n = len(data)
    pos = byte_offset
    is_utf16 = encoding.lower().startswith("utf-16")
    is_utf32 = encoding.lower().startswith("utf-32")
    align = 4 if is_utf32 else (2 if is_utf16 else 1)
    while pos < n:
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


def _scan_export_normalized(data: bytes, *, extra_regex: str = "") -> str | None:
    """Streaming, memory-bounded DLP scanner: checks raw bytes, declared/UTF-8/UTF-16/UTF-32 encodings,
    XML numeric/named entities, and arbitrary-length XML tag stripping one decode at a time (H4, N3, N7)."""
    if not data:
        return None
    # 1. Raw byte scan in bounded chunks (zero extra multi-MB copies)
    blocked = _scan_export(data, extra_regex=extra_regex)
    if blocked:
        return blocked

    # 2. BOM-detected UTF-16 / UTF-32
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        enc = "utf-16-le" if data[:2] == b"\xff\xfe" else "utf-16-be"
        return _scan_text_stream_xml_stripped(_iter_decoded_chunks(data, enc, byte_offset=2), extra_regex=extra_regex)
    if data[:4] in (b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"):
        enc = "utf-32-le" if data[:4] == b"\xff\xfe\x00\x00" else "utf-32-be"
        return _scan_text_stream_xml_stripped(_iter_decoded_chunks(data, enc, byte_offset=4), extra_regex=extra_regex)

    # 3. Declared XML encoding header (if non-UTF-8)
    m_enc = _XML_ENC_RE.search(data[:256])
    if m_enc:
        enc_name = m_enc.group(1).decode("ascii", errors="ignore")
        if enc_name and enc_name.lower() not in ("utf-8", "utf8", "ascii"):
            try:
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded_chunks(data, enc_name), extra_regex=extra_regex
                )
                if blocked:
                    return blocked
            except LookupError:
                pass

    # 4. UTF-8 entity + arbitrary-length XML tag scan (only when XML/entity markers exist!)
    if b"&" in data or b"<" in data:
        blocked = _scan_text_stream_xml_stripped(_iter_decoded_chunks(data, "utf-8"), extra_regex=extra_regex)
        if blocked:
            return blocked

    # 5. NUL-interleaved UTF-16LE / UTF-16BE (e.g. `.xlsb` BIFF12 sharedStrings.bin without BOM), streamed one at a time!
    if b"\x00" in data:
        for offset in (0, 1):
            for enc in ("utf-16-le", "utf-16-be"):
                blocked = _scan_text_stream_xml_stripped(
                    _iter_decoded_chunks(data, enc, byte_offset=offset), extra_regex=extra_regex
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
        return bytes(out)
    except (zlib.error, OSError, EOFError, lzma.LZMAError):
        return None


def _scan_payload(
    data: bytes,
    *,
    extra_regex: str = "",
    _depth: int = 0,
    _budget: list[int] | None = None,
) -> str | None:
    """Universal recursive DLP scanner for exports & deliverables: handles EOCD/prefixed ZIPs, gzip, bz2, xz,
    tarballs, nested OOXML embeddings, UTF-16, XML entities, and arbitrary-length XML tags (H4, N3, N7)."""
    if _depth > MAX_ZIP_SCAN_DEPTH:
        return "export refused: deliverable archive nesting exceeds limit"
    budget = _budget if _budget is not None else [MAX_ARCHIVE_ENTRIES, MAX_ARCHIVE_TOTAL_BYTES]

    if _is_zip_bytes(data):
        # Issue 1: ALWAYS scan outer raw bytes (prefix before PK, trailing bytes, ZIP comment) AND ZIP entries!
        outer_blocked = _scan_export_normalized(data, extra_regex=extra_regex)
        if outer_blocked:
            return outer_blocked
        return _scan_zip_xml(data, extra_regex=extra_regex, _depth=_depth, _budget=budget)

    # Compressed stream detection (gzip, bz2, xz) — N3!
    comp_kind: Literal["gzip", "bz2", "xz"] | None = None
    if data[:2] == b"\x1f\x8b":
        comp_kind = "gzip"
    elif data[:3] == b"BZh":
        comp_kind = "bz2"
    elif data[:6] == b"\xfd7zXZ\x00":
        comp_kind = "xz"

    is_tar = len(data) >= 265 and data[257:262] == b"ustar"
    if comp_kind is not None or is_tar:
        # Always scan raw outer bytes too: headers, PAX records, and anything appended after the last stream/member.
        outer_blocked = _scan_export_normalized(data, extra_regex=extra_regex)
        if outer_blocked:
            return outer_blocked

    if comp_kind is not None:
        cap = min(MAX_ARCHIVE_ENTRY_BYTES, budget[1])
        if cap <= 0:
            return "export refused: deliverable exceeds decompressed size limit"
        inner = _decompress_bounded(data, comp_kind, cap)
        if inner is None:
            return "export refused: unreadable or oversized compressed archive"
        budget[1] -= len(inner)
        if len(inner) > 1_000_000 and len(data) > 0 and (len(inner) / len(data)) > MAX_ARCHIVE_RATIO:
            return "export refused: deliverable archive exceeds compression ratio limit"
        return _scan_payload(inner, extra_regex=extra_regex, _depth=_depth + 1, _budget=budget)

    # Uncompressed POSIX tar archive
    if is_tar:
        try:
            with tarfile.open(fileobj=io.BytesIO(data), mode="r:") as tf:
                for member in tf:
                    budget[0] -= 1
                    if budget[0] < 0:
                        return "export refused: archive contains too many entries"
                    if member.issym() or member.islnk() or member.isdev() or member.isfifo():
                        return "export refused: archive contains unsupported link or device member"
                    blocked_n = _scan_export_normalized(member.name.encode("utf-8", errors="ignore"), extra_regex=extra_regex)
                    if blocked_n:
                        return blocked_n
                    if not member.isfile():
                        continue
                    cap = min(MAX_ARCHIVE_ENTRY_BYTES, budget[1])
                    f = tf.extractfile(member)
                    if f is None:
                        continue
                    chunk = f.read(cap + 1)
                    if len(chunk) > cap:
                        return "export refused: archive exceeds decompressed size limit"
                    budget[1] -= len(chunk)
                    blocked_m = _scan_payload(chunk, extra_regex=extra_regex, _depth=_depth + 1, _budget=budget)
                    if blocked_m:
                        return blocked_m
            return None
        except (tarfile.TarError, EOFError, OSError):
            return "export refused: unreadable archive"

    return _scan_export_normalized(data, extra_regex=extra_regex)


MAX_SNAPSHOT_MEMBERS = MAX_ARCHIVE_ENTRIES
MAX_SNAPSHOT_FILE_BYTES = MAX_ARCHIVE_ENTRY_BYTES
MAX_SNAPSHOT_TOTAL_BYTES = MAX_ARCHIVE_TOTAL_BYTES


def _scan_tar_gz(archive: bytes, *, extra_regex: str = "") -> str | None:
    """Inspect every member inside a snapshot tarball with strict zip-bomb, TarSlip, link, and credential bounds."""
    blocked, _, _ = _inspect_tar_gz(archive, extra_regex=extra_regex)
    return blocked


def _inspect_tar_gz(archive: bytes, *, extra_regex: str = "") -> tuple[str | None, str, int]:
    """Scan every member of a snapshot tarball (including PAX headers & nested archives) AND return a deterministic
    content SHA-256 + uncompressed byte count (Pass2-M20)."""
    budget = [MAX_SNAPSHOT_MEMBERS, MAX_SNAPSHOT_TOTAL_BYTES]
    total_bytes = 0
    file_digests: list[tuple[str, int, str]] = []
    try:
        with tarfile.open(fileobj=io.BytesIO(archive), mode="r:gz") as tf:
            for member in tf:
                budget[0] -= 1
                if budget[0] < 0:
                    return "export refused: snapshot contains too many files", "", 0
                if member.issym() or member.islnk() or member.isdev() or member.isfifo():
                    return "export refused: snapshot contains unsupported link or device member", "", 0
                norm = posixpath.normpath(member.name)
                if member.name.startswith("/") or norm == ".." or norm.startswith("../"):
                    return "export refused: snapshot contains unsafe path", "", 0
                meta_blob = member.name.encode("utf-8", errors="ignore")
                if member.pax_headers:
                    meta_blob += b"\n" + "\n".join(
                        f"{k}={v}" for k, v in member.pax_headers.items()
                    ).encode("utf-8", errors="ignore")
                blocked_meta = _scan_export_normalized(meta_blob, extra_regex=extra_regex)
                if blocked_meta:
                    return blocked_meta, "", 0
                if not member.isfile():
                    continue
                if member.size > MAX_SNAPSHOT_FILE_BYTES:
                    return "export refused: snapshot member exceeds size limit", "", 0
                if budget[1] < 0:
                    return "export refused: snapshot exceeds decompressed size limit", "", 0
                f = tf.extractfile(member)
                if f is None:
                    continue
                cap = min(MAX_SNAPSHOT_FILE_BYTES, budget[1])
                chunk = f.read(cap + 1)
                if len(chunk) > cap:
                    return "export refused: snapshot exceeds decompressed size limit", "", 0
                budget[1] -= len(chunk)
                total_bytes += len(chunk)
                blocked = _scan_payload(chunk, extra_regex=extra_regex, _depth=1, _budget=budget)
                if blocked:
                    return blocked, "", 0
                file_digests.append((norm, len(chunk), hashlib.sha256(chunk).hexdigest()))
    except (tarfile.TarError, zlib.error, EOFError, OSError):
        return "export refused: unreadable snapshot archive", "", 0
    h = hashlib.sha256()
    for name, sz, fh in sorted(file_digests):
        h.update(f"{name}\0{sz}\0{fh}\n".encode("utf-8", errors="surrogateescape"))
    return None, "sha256:" + h.hexdigest(), total_bytes


def _scan_zip_xml(
    archive: bytes,
    *,
    extra_regex: str = "",
    _depth: int = 0,
    _budget: list[int] | None = None,
) -> str | None:
    """Recursively scan all decompressed entries of any ZIP/OOXML archive (including EOCD-prefixed and nested
    ZIP/gzip/bz2/xz payloads) with aligned size, ratio, nesting, UTF-16, and XML entity-decoded DLP checks."""
    if _depth > MAX_ZIP_SCAN_DEPTH:
        return "export refused: deliverable archive nesting exceeds limit"
    # Issue 1: Scan outer archive bytes (prefix before local header, archive comment, trailing bytes) as well!
    outer_blocked = _scan_export_normalized(archive, extra_regex=extra_regex)
    if outer_blocked:
        return outer_blocked
    budget = _budget if _budget is not None else [MAX_ARCHIVE_ENTRIES, MAX_ARCHIVE_TOTAL_BYTES]
    try:
        with zipfile.ZipFile(io.BytesIO(archive), mode="r") as zf:
            if zf.comment:
                blocked_c = _scan_export_normalized(zf.comment, extra_regex=extra_regex)
                if blocked_c:
                    return blocked_c
            for info in zf.infolist():
                budget[0] -= 1
                if budget[0] < 0:
                    return "export refused: deliverable archive contains too many entries"
                blocked_name = _scan_export_normalized(
                    info.filename.encode("utf-8", errors="ignore"), extra_regex=extra_regex
                )
                if blocked_name:
                    return blocked_name
                if info.comment:
                    blocked_ic = _scan_export_normalized(info.comment, extra_regex=extra_regex)
                    if blocked_ic:
                        return blocked_ic
                if info.extra:
                    blocked_ie = _scan_export_normalized(info.extra, extra_regex=extra_regex)
                    if blocked_ie:
                        return blocked_ie
                if info.file_size > MAX_ARCHIVE_ENTRY_BYTES:
                    return "export refused: deliverable entry exceeds size limit"
                if (
                    info.file_size > 1_000_000
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > MAX_ARCHIVE_RATIO
                ):
                    return "export refused: deliverable archive exceeds compression ratio limit"
                cap = min(MAX_ARCHIVE_ENTRY_BYTES, budget[1])
                if cap < 0:
                    return "export refused: deliverable exceeds decompressed size limit"
                with zf.open(info, "r") as mf:
                    data = mf.read(cap + 1)
                if len(data) > cap:
                    return "export refused: deliverable exceeds decompressed size limit"
                budget[1] -= len(data)
                if _is_zip_bytes(data) or data[:2] == b"\x1f\x8b" or data[:3] == b"BZh" or data[:6] == b"\xfd7zXZ\x00":
                    nested_blocked = _scan_payload(
                        data, extra_regex=extra_regex, _depth=_depth + 1, _budget=budget
                    )
                    if nested_blocked:
                        return nested_blocked
                blocked = _scan_export_normalized(data, extra_regex=extra_regex)
                if blocked:
                    return blocked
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
        "warnings",
    }
)


def _whitelist_worker_meta(meta_info: Any) -> dict[str, Any]:
    """Whitelist safe worker metadata keys so an executor can NEVER overwrite server-authoritative fields (N6, Issue 3)."""
    if not isinstance(meta_info, dict):
        return {}
    return {k: v for k, v in meta_info.items() if k in _ALLOWED_WORKER_META_KEYS}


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
    for key in ("slides", "blocks", "sheets", "comments", "revisions", "warnings"):
        lst = clipped.get(key)
        if isinstance(lst, list):
            lst = list(lst)
            clipped[key] = lst
            while len(lst) > 1 and len(json.dumps(clipped, default=str)) > MAX_INSPECT_JSON_BYTES:
                lst.pop()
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

    @server.tool(name="load_data", description="Copy an exported artifact into the sandbox (default path: data/<name>).")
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
                )
                return await out(
                    call, held, labels, {"path": dest, "bytes": len(data), "kind": art["kind"]}, save=save_report
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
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
            "pdfplumber, reportlab, openpyxl, lxml, and Extend-HQ Office processors."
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
                )
                # Gather session inputs + current work files so Click-to-Verify Citation Drawer displays them.
                inputs: list[str] = []
                seen_inputs: set[str] = set()
                with contextlib.suppress(Exception):
                    for inp in await sessions.session_inputs(held.session_id):
                        p = str(inp.get("path") or inp.get("name") or "")
                        if p and not p.startswith(".conclave/") and p not in seen_inputs:
                            seen_inputs.add(p)
                            inputs.append(p)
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

    @server.tool(name="job_status", description="State, exit code and the end of the log for a background job.")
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

    @server.tool(name="write_file", description="Write a text file in the work folder.")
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
                )
                return await out(call, held, labels, {"path": dest, "bytes": len(content.encode())}, save=save_report)
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(name="read_file", description="Read a text file from the work folder (up to 200 KB).")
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

    @server.tool(name="list_files", description="List files in the work folder (three levels deep).")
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
                blocked = await asyncio.to_thread(_scan_payload, data, extra_regex=extra_rx)
                if blocked:
                    return text_result(blocked, is_error=True)
                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                fname = _name(src, name)
                content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
                gate = await core.check_tool_approval(
                    call.claims.task_id,
                    "sandbox.export",
                    {"path": src, "name": fname, "bytes": len(data), "content_sha256": content_sha256},
                )
                gstatus = gate.get("status")
                if gstatus == "approval_required" and gate.get("approval_id"):
                    meta = ToolResultMeta(
                        label_ids=labels,
                        server=SERVER,
                        epoch=call.claims.epoch,
                        task_id=call.claims.task_id,
                        status="approval_required",
                        approval_id=gate["approval_id"],
                    )
                    return CallToolResult(
                        content=[
                            TextContent(
                                type="text",
                                text=json.dumps({"status": "approval_required", "approval_id": gate["approval_id"]}),
                            )
                        ],
                        isError=False,
                        _meta={CONCLAVE_META_KEY: meta.model_dump()},
                    )
                if gstatus in ("declined", "blocked"):
                    return text_result(str(gate.get("reason") or "export declined by approval policy"), is_error=True)
                if gstatus not in ("ok", "approved"):
                    return text_result("export refused: unexpected approval gate state", is_error=True)
                uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
                _EXT_KINDS = {
                    ".pptx": "pptx",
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
                blocked, content_sha256, content_bytes = await asyncio.to_thread(
                    _inspect_tar_gz, data, extra_regex=str(rt_cfg.get("export_deny_regex") or "")
                )
                if blocked:
                    return text_result(blocked, is_error=True)
                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                gate = await core.check_tool_approval(
                    call.claims.task_id,
                    "sandbox.snapshot",
                    {"name": "snapshot.tgz", "bytes": content_bytes, "content_sha256": content_sha256},
                )
                gstatus = gate.get("status")
                if gstatus == "approval_required" and gate.get("approval_id"):
                    meta = ToolResultMeta(
                        label_ids=labels,
                        server=SERVER,
                        epoch=call.claims.epoch,
                        task_id=call.claims.task_id,
                        status="approval_required",
                        approval_id=gate["approval_id"],
                    )
                    return CallToolResult(
                        content=[
                            TextContent(
                                type="text",
                                text=json.dumps({"status": "approval_required", "approval_id": gate["approval_id"]}),
                            )
                        ],
                        isError=False,
                        _meta={CONCLAVE_META_KEY: meta.model_dump()},
                    )
                if gstatus in ("declined", "blocked"):
                    return text_result(str(gate.get("reason") or "snapshot declined by approval policy"), is_error=True)
                if gstatus not in ("ok", "approved"):
                    return text_result("snapshot refused: unexpected approval gate state", is_error=True)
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

    async def _task_created_iso(call: Call) -> str:
        """Fetch immutable root task creation timestamp so audit trails carry a real date while remaining
        byte-deterministic across retries and separate processes."""
        if hasattr(core, "task"):
            try:
                trow = await core.task(call.claims.root_task)
                raw_ts = trow.get("created_at") if isinstance(trow, dict) else None
                if raw_ts:
                    dt = datetime.fromisoformat(str(raw_ts))
                    return dt.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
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
        if include_sources and snapshot_key:
            call_digest = hashlib.sha256(snapshot_key.encode("utf-8")).hexdigest()
            if hasattr(store, "snapshot_sources"):
                try:
                    cited = await store.snapshot_sources(call.claims.root_task, call_digest, cited)
                except Exception:  # noqa: BLE001 - fallback for in-memory or pre-migration stores
                    cited = _mem_source_snapshots.setdefault((call.claims.root_task, call_digest), cited)
            else:
                cited = _mem_source_snapshots.setdefault((call.claims.root_task, call_digest), cited)
        return (
            DeliverableProvenance(
                space_id=call.claims.space,
                epoch=call.claims.epoch,
                task_id=call.claims.task_id,
                root_task_id=call.claims.root_task,
                sources=cited,
                generated_at=created_iso,
            ),
            cited,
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

    @server.tool(
        name="office_inspect",
        description=(
            "Inspect a Word (.docx/.doc/.odt), Excel (.xlsx/.xlsm/.xlsb/.xls/.csv), or PowerPoint "
            "(.pptx/.ppt/.odp/.odg) file using Extend-HQ's Rust processors (extend-pages, duke-sheets, "
            "extend-slides). Returns structured blocks/sheets/slides, evaluated Excel formulas, comments, "
            "tracked revisions, and citation sourceRefs."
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
    ) -> CallToolResult:
        try:
            call = await guard.check("office_inspect")
            async with sessions.use(call, "office_inspect") as held:
                data, src_name, pre_labels, art = await _load_office_input(
                    call, held, path, artifact_id, taint_now=False
                )
                gate_args: dict[str, Any] = {"name": src_name, "bytes": len(data)}
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                else:
                    gate_args["path"] = src_name
                gate = await core.check_tool_approval(call.claims.task_id, "sandbox.office_inspect", gate_args)
                gstatus = gate.get("status")
                if gstatus == "approval_required" and gate.get("approval_id"):
                    return _approval_required_result(call, pre_labels, gate["approval_id"])
                if gstatus in ("declined", "blocked"):
                    return text_result(str(gate.get("reason") or "office inspect declined by approval policy"), is_error=True)
                if gstatus not in ("ok", "approved"):
                    return text_result("office inspect refused: unexpected approval gate state", is_error=True)

                await sessions.taint(call, held, art["label_ids"] if art else None)
                if art and artifact_id:
                    await sessions.record_input(held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"]))
                labels = await sessions.sync_reads(call, held)
                try:
                    validate_office_input_bounds(data)
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "inspect",
                        data=data,
                        params={
                            "filename": src_name,
                            "sheet_name": sheet_name,
                            "include_revisions": include_revisions,
                            "include_notes": include_notes,
                            "export_html": export_html,
                            "table_format": table_format,
                        },
                    )
                    inspected = _cap_server_inspect_payload(worker_res["result"])
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"office inspect failed: {exc}")

                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "office_inspect",
                    {"source": src_name, "bytes": len(data)},
                )
                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                safe_src = _redact_evidence_text(src_name, 300, extra_rx)
                ev = {
                    "kind": "sandbox_cell",
                    "title": _redact_evidence_text(f"Office inspect {posixpath.basename(src_name)}", 200, extra_rx),
                    "inputs": [safe_src],
                    "code": _redact_evidence_text(f"# Extend-HQ Office Inspect on {src_name}", 500, extra_rx),
                    "stdout": _redact_evidence_text(f"Inspected {posixpath.basename(src_name)} ({len(data)} bytes)", 500, extra_rx),
                    "exit_code": 0,
                }
                return await out(
                    call,
                    held,
                    labels,
                    {**inspected, "source": src_name},
                    object_ref=f"office:inspect:{_name(src_name, None)}",
                    evidence=ev,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except (FileNotFoundError, ValueError) as exc:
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
        try:
            call = await guard.check("office_export_html")
            async with sessions.use(call, "office_export_html") as held:
                data, src_name, pre_labels, art = await _load_office_input(
                    call, held, path, artifact_id, taint_now=False
                )
                gate_args: dict[str, Any] = {"name": src_name, "bytes": len(data)}
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                else:
                    gate_args["path"] = src_name
                gate = await core.check_tool_approval(call.claims.task_id, "sandbox.office_export_html", gate_args)
                gstatus = gate.get("status")
                if gstatus == "approval_required" and gate.get("approval_id"):
                    return _approval_required_result(call, pre_labels, gate["approval_id"])
                if gstatus in ("declined", "blocked"):
                    return text_result(str(gate.get("reason") or "office export declined by approval policy"), is_error=True)
                if gstatus not in ("ok", "approved"):
                    return text_result("office export refused: unexpected approval gate state", is_error=True)

                await sessions.taint(call, held, art["label_ids"] if art else None)
                if art and artifact_id:
                    await sessions.record_input(held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"]))
                labels = await sessions.sync_reads(call, held)
                try:
                    validate_office_input_bounds(data)
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "export_content",
                        data=data,
                        params={
                            "filename": src_name,
                            "table_format": table_format,
                            "include_revisions": include_revisions,
                            "include_notes": include_notes,
                            "sheet_name": sheet_name,
                        },
                    )
                    exported = _cap_server_inspect_payload(worker_res["result"])
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"office export failed: {exc}")

                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "office_export_html",
                    {"source": src_name, "table_format": table_format},
                )
                return await out(call, held, labels, {**exported, "source": src_name})
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except (FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="office_create",
        description=(
            "Create an executive-grade Word (.docx), Excel (.xlsx with live evaluated formulas via DukeSheets), or "
            "16:9 widescreen PowerPoint (.pptx with KPI cards, high-DPI charts, styled tables, multi-column cards, "
            "callouts, and speaker notes) file using Extend-HQ processors, with embedded provenance and DLP scanning.\n"
            "For PPTX, each item in `sections` is one slide and supports:\n"
            "- `heading` (str, required): slide title; optional `kicker` (short category tag), `subtitle` (takeaway line), "
            "`layout` ('section' for a dark divider slide), `notes` (speaker notes)\n"
            "- `metrics` (list of 2-4 KPI cards): `{label, value, delta?, tone?: 'positive'|'negative'|'warning'}`\n"
            "- `chart`: `{type: 'bar'|'horizontal_bar'|'grouped_bar'|'stacked_bar'|'line'|'area'|'donut'|'waterfall', "
            "title?, labels: [...], series: [{name, values: [...]}], value_prefix?, value_suffix?}` (auto-splits side-by-side with bullets/text)\n"
            "- `table`: `{columns: [...], rows: [[...]], total_row?: bool, footnote?: str}` (auto-proportioned, numeric right-aligned)\n"
            "- `columns` (list of 2-3 cards): `{heading, bullets?: [...], text?, tone?}`\n"
            "- `bullets` (list[str], supports `**Bold lead:** text`), `text` (str), `callout`: `{title?, text, tone?}`.\n"
            "Pass `theme`: 'institutional' (crisp light + navy, default), 'midnight' (dark executive), or 'forest' (emerald)."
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
        theme: Literal["institutional", "midnight", "forest"] = "institutional",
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
                    },
                    default=str,
                ).encode("utf-8", errors="replace")
                raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_blob, extra_regex=extra_rx)
                if raw_blocked:
                    return text_result(raw_blocked, is_error=True)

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
                    create_params.update(
                        {
                            "sections": sections,
                            "tables": tables,
                            "template": "office_create_pptx",
                            "theme": theme,
                            "include_provenance_slide": include_provenance_slide,
                        }
                    )

                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                created_iso = await _task_created_iso(call)
                snap_key = f"office_create:{dest}:{hashlib.sha256(raw_blob).hexdigest()}:{fmt}:{theme}:{include_provenance_slide}"
                prov, _ = await _provenance_for(call, created_iso=created_iso, include_sources=True, snapshot_key=snap_key)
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
                    await asyncio.to_thread(
                        verify_office_output_invariants, data, fmt=fmt, expected_provenance=prov
                    )
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"office create failed: {exc}")

                blocked = await asyncio.to_thread(_scan_zip_xml, data, extra_regex=extra_rx)
                if blocked:
                    return await labeled_error(call, labels, blocked)

                fname = _name(dest, artifact_name)
                if not fname.lower().endswith(f".{fmt}"):
                    fname = f"{fname}.{fmt}"
                content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()

                gate = await core.check_tool_approval(
                    call.claims.task_id,
                    "sandbox.office_create",
                    {
                        "path": dest,
                        "name": fname,
                        "format": fmt,
                        "export_artifact": bool(export_artifact),
                        "bytes": len(data),
                        "content_sha256": content_sha256,
                    },
                )
                gstatus = gate.get("status")
                if gstatus == "approval_required" and gate.get("approval_id"):
                    return _approval_required_result(call, labels, gate["approval_id"])
                if gstatus in ("declined", "blocked"):
                    return await labeled_error(
                        call, labels, str(gate.get("reason") or "office creation declined by approval policy")
                    )
                if gstatus not in ("ok", "approved"):
                    return await labeled_error(call, labels, "office creation refused: unexpected approval gate state")

                _, cited = await _provenance_for(call, created_iso=created_iso, include_sources=True)
                await backend.put_file(held.handle, dest, data)
                save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
                artifact_ids: list[str] = []
                artifact_id: str | None = None
                if export_artifact:
                    uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
                    artifact_id = await core.create_artifact(
                        space_id=call.claims.space,
                        epoch=call.claims.epoch,
                        task_id=call.claims.task_id,
                        label_ids=labels,
                        uri=uri,
                        kind=fmt,
                        name=fname,
                        size_bytes=len(data),
                        content_sha256=content_sha256,
                        render_mode=fmt,
                        title=title or fname,
                        revise_same_name=True,
                    )
                    artifact_ids.append(artifact_id)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "office_create",
                    {"path": dest, "artifact_id": artifact_id, "format": fmt, "bytes": len(data), "sources": cited[:50]},
                )
                ev = {
                    "kind": "sandbox_cell",
                    "title": _redact_evidence_text(f"Created {fname} ({meta_info.get('processor')})", 200, extra_rx),
                    "format": fmt,
                    "artifact_id": artifact_id,
                    "watermark": _redact_evidence_text(prov.watermark, 500, extra_rx),
                    "inputs": [_redact_evidence_text(c, 200, extra_rx) for c in cited[:20]],
                    "code": _redact_evidence_text(
                        f"# Extend-HQ Office Create ({meta_info.get('processor')}) -> {dest}", 500, extra_rx
                    ),
                    "stdout": _redact_evidence_text(
                        f"Created {dest} ({len(data)} bytes, sha256={content_sha256[:23]}…)", 500, extra_rx
                    ),
                    "exit_code": 0,
                }
                payload_out: dict[str, Any] = {
                    **meta_info,
                    "path": dest,
                    "name": fname,
                    "format": fmt,
                    "bytes": len(data),
                    "content_sha256": content_sha256,
                    "watermark": prov.watermark,
                    "sources": cited,
                }
                if artifact_id:
                    payload_out["artifact_id"] = artifact_id
                return await out(
                    call,
                    held,
                    labels,
                    payload_out,
                    artifact_ids=artifact_ids or None,
                    object_ref=f"office:create:{fname}",
                    evidence=ev,
                    save=save_report,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="office_mutate",
        description=(
            "Edit, update, or mutate an existing Word (.docx), Excel (.xlsx/.xlsm/.xlsb/.xls), or PowerPoint "
            "(.pptx) file in /work or by artifact_id using Extend-HQ processors (extend-pages, duke-sheets, "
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
            "PowerPoint operations: replace_text, update_shape_text, update_table_cell, set_speaker_notes, add_slide, delete_slide, reorder_slides."
        ),
    )
    async def office_mutate(
        operations: list[dict[str, Any]],
        path: str | None = None,
        artifact_id: str | None = None,
        output_path: str | None = None,
        title: str | None = None,
        export_artifact: bool = True,
        artifact_name: str | None = None,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_mutate")
            async with sessions.use(call, "office_mutate") as held:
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
                    validate_office_input_bounds(src_bytes)
                except ValueError as exc:
                    return await labeled_error(call, prospective_labels, f"office mutate failed: {exc}")

                # Permanently record session taint & input BEFORE streaming labeled bytes into the live sandbox.
                await sessions.taint(call, held, src_art_labels or None)
                if src_art and artifact_id:
                    await sessions.record_input(
                        held, artifact_id, str(src_art["name"]), str(src_art["name"]), src_art_labels
                    )
                labels = await sessions.sync_reads(call, held)

                created_iso = await _task_created_iso(call)
                src_sha = hashlib.sha256(src_bytes).hexdigest()[:24]
                snap_key = f"office_mutate:{src_name}:{src_sha}:{dest}:{hashlib.sha256(raw_ops_blob).hexdigest()}"
                prov, _ = await _provenance_for(call, created_iso=created_iso, include_sources=True, snapshot_key=snap_key)
                mutate_params: dict[str, Any] = {
                    "filename": src_name,
                    "operations": operations,
                    "title": title,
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
                    await asyncio.to_thread(
                        verify_office_output_invariants,
                        out_bytes,
                        original_bytes=src_bytes,
                        fmt=fmt,
                        expected_provenance=prov,
                    )
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"office mutate failed: {exc}")

                blocked = await asyncio.to_thread(_scan_zip_xml, out_bytes, extra_regex=extra_rx)
                if blocked:
                    return await labeled_error(call, labels, blocked)

                if not dest.lower().endswith(f".{fmt}"):
                    dest = f"{posixpath.splitext(dest)[0]}.{fmt}"
                fname = _name(dest, artifact_name)
                if not fname.lower().endswith(f".{fmt}"):
                    fname = f"{fname}.{fmt}"
                content_sha256 = "sha256:" + hashlib.sha256(out_bytes).hexdigest()

                gate_args: dict[str, Any] = {
                    "source": src_name,
                    "output_path": dest,
                    "name": fname,
                    "format": fmt,
                    "export_artifact": bool(export_artifact),
                    "operation_count": len(operations),
                    "bytes": len(out_bytes),
                    "content_sha256": content_sha256,
                }
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                gate = await core.check_tool_approval(call.claims.task_id, "sandbox.office_mutate", gate_args)
                gstatus = gate.get("status")
                if gstatus == "approval_required" and gate.get("approval_id"):
                    return _approval_required_result(call, labels, gate["approval_id"])
                if gstatus in ("declined", "blocked"):
                    return await labeled_error(
                        call, labels, str(gate.get("reason") or "office mutation declined by approval policy")
                    )
                if gstatus not in ("ok", "approved"):
                    return await labeled_error(
                        call, labels, "office mutation refused: unexpected approval gate state"
                    )

                _, cited = await _provenance_for(call, created_iso=created_iso, include_sources=True)
                await backend.put_file(held.handle, dest, out_bytes)
                save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
                artifact_ids: list[str] = []
                new_artifact_id: str | None = None
                if export_artifact:
                    uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, out_bytes)
                    new_artifact_id = await core.create_artifact(
                        space_id=call.claims.space,
                        epoch=call.claims.epoch,
                        task_id=call.claims.task_id,
                        label_ids=labels,
                        uri=uri,
                        kind=fmt,
                        name=fname,
                        size_bytes=len(out_bytes),
                        content_sha256=content_sha256,
                        render_mode=fmt,
                        parent_artifact_id=artifact_id or None,
                        revise_same_name=True,
                    )
                    artifact_ids.append(new_artifact_id)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "office_mutate",
                    {
                        "source": src_name,
                        "output_path": dest,
                        "artifact_id": new_artifact_id,
                        "format": fmt,
                        "operations": len(operations),
                        "bytes": len(out_bytes),
                        "sources": cited[:50],
                    },
                )
                ev = {
                    "kind": "sandbox_cell",
                    "title": _redact_evidence_text(f"Mutated {fname} ({meta_info.get('processor')})", 200, extra_rx),
                    "format": fmt,
                    "artifact_id": new_artifact_id,
                    "watermark": _redact_evidence_text(prov.watermark, 500, extra_rx),
                    "inputs": [_redact_evidence_text(x, 200, extra_rx) for x in [src_name, *cited][:20]],
                    "code": _redact_evidence_text(
                        f"# Extend-HQ Office Mutate ({meta_info.get('processor')}) {src_name} -> {dest}\n# {len(operations)} operation(s)",
                        500,
                        extra_rx,
                    ),
                    "stdout": _redact_evidence_text(
                        f"Mutated {dest} ({len(out_bytes)} bytes, sha256={content_sha256[:23]}…)", 500, extra_rx
                    ),
                    "exit_code": 0,
                }
                payload_out: dict[str, Any] = {
                    **meta_info,
                    "source": src_name,
                    "output_path": dest,
                    "name": fname,
                    "format": fmt,
                    "bytes": len(out_bytes),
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
                    object_ref=f"office:mutate:{fname}",
                    evidence=ev,
                    save=save_report,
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
            "evaluated Excel formulas via DukeSheets, 16:9 widescreen .pptx IC deck with KPI cards, high-DPI charts, "
            "styled tables & callouts via extend-slides, or .pdf IC memo) carrying embedded Conclave provenance, and export it as an artifact.\n"
            "For PPTX `sections`, pass `{heading, kicker?, subtitle?, layout?, metrics?, chart?, table?, columns?, bullets?, text?, callout?, notes?}`."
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
        theme: Literal["institutional", "midnight", "forest"] = "institutional",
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
                kind = fmt

                async def _build_bytes(prov_obj: DeliverableProvenance) -> bytes:
                    if fmt == "pdf":
                        return await asyncio.to_thread(
                            build_ic_memo_pdf,
                            title=title,
                            subtitle=subtitle,
                            sections=sections,
                            tables=tables,
                            provenance=prov_obj,
                        )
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
                                "include_provenance_slide": include_provenance_slide,
                            }
                        )
                    res = await run_office_in_executor(backend, held.handle, "create", params=w_params, provenance=prov_obj)
                    out_b: bytes = res["data"]
                    await asyncio.to_thread(
                        verify_office_output_invariants, out_b, fmt=fmt, expected_provenance=prov_obj
                    )
                    return out_b

                await sessions.taint(call, held)
                labels = await sessions.sync_reads(call, held)
                created_iso = await _task_created_iso(call)
                snap_key = f"render_deliverable:{fname}:{fmt}:{template}:{theme}:{include_provenance_slide}:{hashlib.sha256(raw_input_blob).hexdigest()}"
                prov, _ = await _provenance_for(call, created_iso=created_iso, include_sources=True, snapshot_key=snap_key)
                try:
                    data = await _build_bytes(prov)
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(call, labels, f"deliverable render failed: {exc}")

                blocked = await asyncio.to_thread(
                    _scan_zip_xml if fmt in ("docx", "xlsx", "pptx") else _scan_export_normalized,
                    data,
                    extra_regex=extra_rx,
                )
                if blocked:
                    return await labeled_error(call, labels, blocked)

                content_sha256 = "sha256:" + hashlib.sha256(data).hexdigest()
                gate = await core.check_tool_approval(
                    call.claims.task_id,
                    "sandbox.render_deliverable",
                    {
                        "path": f"deliverables/{fname}",
                        "name": fname,
                        "format": fmt,
                        "template": template,
                        "export_artifact": True,
                        "bytes": len(data),
                        "content_sha256": content_sha256,
                    },
                )
                gstatus = gate.get("status")
                if gstatus == "approval_required" and gate.get("approval_id"):
                    return _approval_required_result(call, labels, gate["approval_id"])
                if gstatus in ("declined", "blocked"):
                    return await labeled_error(
                        call, labels, str(gate.get("reason") or "deliverable declined by approval policy")
                    )
                if gstatus not in ("ok", "approved"):
                    return await labeled_error(call, labels, "deliverable refused: unexpected approval gate state")

                _, cited = await _provenance_for(call, created_iso=created_iso, include_sources=True)
                dest_rel = safe_user_path(f"deliverables/{fname}")
                await backend.put_file(held.handle, dest_rel, data)
                save_report = await sessions.save_workspace(held, interim=False, own_paths={dest_rel})
                uri = await artifacts.put(call.claims.space, call.claims.epoch, fname, data)
                artifact_id = await core.create_artifact(
                    space_id=call.claims.space,
                    epoch=call.claims.epoch,
                    task_id=call.claims.task_id,
                    label_ids=labels,
                    uri=uri,
                    kind=kind,
                    name=fname,
                    size_bytes=len(data),
                    content_sha256=content_sha256,
                    render_mode=fmt,
                    title=title or fname,
                    revise_same_name=True,
                )
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "render_deliverable",
                    {
                        "artifact_id": artifact_id,
                        "name": fname,
                        "format": fmt,
                        "template": template,
                        "bytes": len(data),
                        "sources": cited[:50],
                    },
                )
                ev = {
                    "kind": "sandbox_cell",
                    "title": _redact_evidence_text(f"Deliverable {fname} ({fmt.upper()})", 200, extra_rx),
                    "template": template,
                    "format": fmt,
                    "artifact_id": artifact_id,
                    "watermark": _redact_evidence_text(prov.watermark, 500, extra_rx),
                    "inputs": [_redact_evidence_text(c, 200, extra_rx) for c in cited[:20]],
                    "code": _redact_evidence_text(
                        f"# Conclave Deliverable Generator ({template} -> {fname})\n# Embedded watermark: {prov.watermark}",
                        500,
                        extra_rx,
                    ),
                    "stdout": _redact_evidence_text(
                        f"Generated {fname} ({len(data)} bytes, sha256={content_sha256[:23]}…)", 500, extra_rx
                    ),
                    "exit_code": 0,
                }
                return await out(
                    call,
                    held,
                    labels,
                    {
                        "artifact_id": artifact_id,
                        "name": fname,
                        "format": fmt,
                        "bytes": len(data),
                        "watermark": prov.watermark,
                        "content_sha256": content_sha256,
                        "sources": cited,
                    },
                    artifact_ids=[artifact_id],
                    object_ref=f"deliverable:{fname}",
                    evidence=ev,
                    save=save_report,
                )
        except PermissionError as exc:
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
        if had and had.get("sandbox_id"):
            await store.event(had["sandbox_id"], had["session_id"], call.claims.task_id, "reset", {})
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
        if had.get("sandbox_id"):
            await store.event(had["sandbox_id"], had["session_id"], call.claims.task_id, "release", {})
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

    app.router.lifespan_context = lifespan
    return app


def main() -> None:
    disable_process_dumpable()
    uvicorn.run(http_app(create()), host=os.environ.get("HOST", "127.0.0.1"), port=int(os.environ.get("PORT", "8301")))
