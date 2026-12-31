from __future__ import annotations

import io
import tarfile
import threading

from sandbox_mcp.export_checks import tar_scan, zip_scan
from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.decompression import _BoundedDecompressStream
from sandbox_mcp.export_checks.file_kinds import (
    _compressed_kind,
    _is_tar_bytes,
    _is_zip_bytes,
)
from sandbox_mcp.export_checks.limits import (
    _EXPORT_MAX_NESTED_BYTES,
    MAX_ZIP_SCAN_DEPTH,
)
from sandbox_mcp.export_checks.streams import _PrefixStream
from sandbox_mcp.export_checks.tar_headers import _precheck_tar_bytes, _TarDlpAbort, _TarHeaderGuardAbort
from sandbox_mcp.export_checks.tar_members import _read_bounded_single_copy
from sandbox_mcp.export_checks.text_streams import _scan_stream_normalized
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.office.limits import (
    MAX_ARCHIVE_ENTRIES,
    MAX_ARCHIVE_ENTRY_BYTES,
    MAX_ARCHIVE_RATIO,
    MAX_ARCHIVE_TOTAL_BYTES,
)


def _scan_archive_payload(
    data: bytes,
    extra_regex: str,
    _depth: int,
    max_entries: int,
    max_entry_bytes: int,
    max_total_bytes: int,
    max_ratio: int,
    deadline: float | None,
    cancel_event: threading.Event | None,
    strict_polyglot: bool,
    budget,
    is_tar,
) -> str | None:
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
                blocked_t, end_cursor = tar_scan._scan_tar_stream_dlp(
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
                if strict_polyglot and (
                    b"PK\x05\x06" in data[end_cursor:] or b"PK\x03\x04" in data[end_cursor:]
                ):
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
        return zip_scan._scan_zip_xml(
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

    return _scan_export_normalized(
        data, extra_regex=extra_regex, deadline=deadline, cancel_event=cancel_event
    )


def _scan_decompressed_payload(
    data: bytes,
    extra_regex: str,
    _depth: int,
    max_entries: int,
    max_entry_bytes: int,
    max_total_bytes: int,
    max_ratio: int,
    deadline: float | None,
    cancel_event: threading.Event | None,
    strict_polyglot: bool,
    budget,
    comp_kind,
    cap,
    dstream,
    head,
) -> str | None:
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
                b_z = zip_scan._scan_zip_xml(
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
                        blocked_t, end_cursor = tar_scan._scan_tar_stream_dlp(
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
            return _scan_decompressed_payload(
                data,
                extra_regex,
                _depth,
                max_entries,
                max_entry_bytes,
                max_total_bytes,
                max_ratio,
                deadline,
                cancel_event,
                strict_polyglot,
                budget,
                comp_kind,
                cap,
                dstream,
                head,
            )
        except TimeoutError as exc:
            return f"export refused: {exc}"
        except _TarDlpAbort as exc:
            return str(exc)
        except _TarHeaderGuardAbort as exc:
            return f"export refused: {exc}"
        except ValueError as exc:
            return f"export refused: unreadable or oversized compressed archive ({exc})"

    return _scan_archive_payload(
        data,
        extra_regex,
        _depth,
        max_entries,
        max_entry_bytes,
        max_total_bytes,
        max_ratio,
        deadline,
        cancel_event,
        strict_polyglot,
        budget,
        is_tar,
    )
