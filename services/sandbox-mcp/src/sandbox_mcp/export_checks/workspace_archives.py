from __future__ import annotations

import hashlib
import posixpath
import tarfile
import threading
import zlib

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.decompression import _BoundedDecompressStream
from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes
from sandbox_mcp.export_checks.payload_scan import _scan_payload
from sandbox_mcp.export_checks.streams import _PrefixStream
from sandbox_mcp.export_checks.tar_headers import _TarDlpAbort, _TarHeaderGuardAbort
from sandbox_mcp.export_checks.tar_members import _validate_tar_member_and_meta
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.office.limits import MAX_ARCHIVE_ENTRIES, MAX_ARCHIVE_ENTRY_BYTES, MAX_ARCHIVE_TOTAL_BYTES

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
            max_bytes=MAX_SNAPSHOT_TOTAL_BYTES + MAX_SNAPSHOT_MEMBERS * 1024 + 65_536,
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
