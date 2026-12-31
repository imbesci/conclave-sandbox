from __future__ import annotations

import io
import posixpath
import tarfile
import threading

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.decompression import _BoundedDecompressStream
from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes, _is_zip_bytes
from sandbox_mcp.export_checks.limits import (
    _ARCHIVE_EXPORT_EXTS,
    _DISALLOWED_BINARY_EXCEL_EXTS,
    _EXPORT_MAX_ENTRIES,
    _EXPORT_MAX_ENTRY_BYTES,
    _EXPORT_MAX_NESTED_BYTES,
    _EXPORT_MAX_RATIO,
    _EXPORT_MAX_TOTAL_BYTES,
    _MAX_TAR_META_GAP,
    _OLE2_MAGIC,
    _OOXML_EXPORT_EXTS,
    MAX_ZIP_SCAN_DEPTH,
)
from sandbox_mcp.export_checks.streams import _PrefixStream
from sandbox_mcp.export_checks.tar_headers import _precheck_tar_bytes, _TarHeaderGuardAbort
from sandbox_mcp.export_checks.tar_members import _read_bounded_single_copy, _validate_tar_member_and_meta
from sandbox_mcp.office.audit.archives import audit_ooxml_zip_stream
from sandbox_mcp.office.audit.flat_odf import looks_like_flat_odf_bytes, stream_looks_like_flat_odf
from sandbox_mcp.office.audit.odf_files import audit_odf_flat_xml
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer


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
                None
                if (member.offset_data - meta_cursor) > _MAX_TAR_META_GAP
                else seekable_bytes[meta_cursor : member.offset_data]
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
                return (
                    "workbook export blocked: archive contains hidden ZIP payload in tar metadata",
                    meta_cursor,
                )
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
        may_be_nested = (
            is_known
            or is_fodf
            or head[:4] == b"PK\x03\x04"
            or _compressed_kind(head) is not None
            or head.startswith(_OLE2_MAGIC)
        )
        if may_be_nested:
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
            if (
                expect_ooxml
                or is_fodf
                or head[:4] == b"PK\x03\x04"
                or _compressed_kind(head) is not None
                or head.startswith(_OLE2_MAGIC)
            ):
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
                    nested_bytes,
                    expect_ooxml or is_fodf,
                    depth=depth + 1,
                    deadline=deadline,
                    cancel_event=cancel_event,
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

    if looks_like_flat_odf_bytes(raw):
        return audit_odf_flat_xml(raw, deadline=deadline, cancel_event=cancel_event)

    return "workbook export blocked: file is not a valid OOXML package" if expect_ooxml else None
