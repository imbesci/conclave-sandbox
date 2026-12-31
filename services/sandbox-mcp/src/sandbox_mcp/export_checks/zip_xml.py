from __future__ import annotations

import io
import tarfile
import threading
import zipfile
import zlib

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.decoded_views import _scan_bytes_decoded_views
from sandbox_mcp.export_checks.decompression import _BoundedDecompressStream
from sandbox_mcp.export_checks.file_kinds import (
    _compressed_kind,
    _is_compressed_or_tar_bytes,
    _is_tar_bytes,
    _is_zip_bytes,
)
from sandbox_mcp.export_checks.limits import (
    _EXPORT_MAX_NESTED_BYTES,
    _MAX_TAR_META_GAP,
    _SCAN_CHUNK_BYTES,
    _SCAN_OVERLAP_BYTES,
    _XML_ENC_RE,
    MAX_ZIP_SCAN_DEPTH,
)
from sandbox_mcp.export_checks.streams import _PrefixStream
from sandbox_mcp.export_checks.tar_headers import _precheck_tar_bytes, _TarDlpAbort, _TarHeaderGuardAbort
from sandbox_mcp.export_checks.tar_members import _read_bounded_single_copy, _validate_tar_member_and_meta
from sandbox_mcp.export_checks.text_streams import _is_safe_text_encoding, _scan_stream_normalized
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized, _scan_text_stream_xml_stripped
from sandbox_mcp.office.limits import (
    MAX_ARCHIVE_ENTRIES,
    MAX_ARCHIVE_ENTRY_BYTES,
    MAX_ARCHIVE_RATIO,
    MAX_ARCHIVE_TOTAL_BYTES,
)
from sandbox_mcp.office.zip_files.checking import (
    iter_verified_zip_chunks,
    validate_zip_pre_open,
    validate_zip_strict_layout,
)
from sandbox_mcp.office.zip_files.end_record import _ZIP_EOCD_SIG, _ZIP_TAIL_SCAN_BYTES, ZipTailBuffer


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
                None
                if (member.offset_data - meta_cursor) > _MAX_TAR_META_GAP
                else seekable_bytes[meta_cursor : member.offset_data]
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


def _scan_zip_entries(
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
    entries_iter,
) -> str | None:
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
                        info.comment,
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    ) or _scan_bytes_decoded_views(
                        info.comment,
                        extra_regex=extra_regex,
                        deadline=deadline,
                        cancel_event=cancel_event,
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
        return _scan_zip_entries(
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
            entries_iter,
        )

    try:
        eocd = validate_zip_pre_open(archive, max_entries=max_entries)
    except ValueError as exc:
        return f"export refused: {exc}"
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
                            b"\x00\x00" in chunk
                            or (raw_carry.endswith(b"\x00") and chunk.startswith(b"\x00"))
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

                def _iter_entry_decoded(enc: str, *, byte_offset: int = 0, _info: zipfile.ZipInfo = info):
                    align = (
                        4
                        if enc.lower().startswith("utf-32")
                        else (2 if enc.lower().startswith("utf-16") else 1)
                    )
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
                    if (
                        enc_name
                        and enc_name.lower() not in ("utf-8", "utf8", "ascii")
                        and _is_safe_text_encoding(enc_name)
                    ):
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
