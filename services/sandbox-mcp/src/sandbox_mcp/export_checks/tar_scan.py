from __future__ import annotations

import tarfile
import threading

from sandbox_mcp.export_checks import payload_scan
from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.file_kinds import (
    _compressed_kind,
    _is_tar_bytes,
)
from sandbox_mcp.export_checks.limits import (
    _EXPORT_MAX_NESTED_BYTES,
    _MAX_TAR_META_GAP,
    MAX_ZIP_SCAN_DEPTH,
)
from sandbox_mcp.export_checks.streams import _PrefixStream
from sandbox_mcp.export_checks.tar_headers import _TarDlpAbort, _TarHeaderGuardAbort
from sandbox_mcp.export_checks.tar_members import _read_bounded_single_copy, _validate_tar_member_and_meta
from sandbox_mcp.export_checks.text_streams import _scan_stream_normalized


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
            blocked_m = payload_scan._scan_payload(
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
                        blocked_z = payload_scan._scan_payload(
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
