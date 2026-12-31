from __future__ import annotations

import io
import threading
import zipfile
import zlib

from sandbox_mcp.export_checks import payload_scan
from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.decoded_views import _scan_bytes_decoded_views
from sandbox_mcp.export_checks.file_kinds import (
    _is_compressed_or_tar_bytes,
)
from sandbox_mcp.export_checks.limits import (
    _EXPORT_MAX_NESTED_BYTES,
    _SCAN_CHUNK_BYTES,
    _SCAN_OVERLAP_BYTES,
    _XML_ENC_RE,
    MAX_ZIP_SCAN_DEPTH,
)
from sandbox_mcp.export_checks.text_streams import _is_safe_text_encoding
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
                nested_blocked = payload_scan._scan_payload(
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
                    nested_blocked = payload_scan._scan_payload(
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
