from __future__ import annotations

import threading

from sandbox_mcp.export_checks.decompression import _BoundedDecompressStream
from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes, _is_zip_bytes
from sandbox_mcp.export_checks.limits import (
    _DISALLOWED_BINARY_EXCEL_EXTS,
    _EXPORT_MAX_ENTRIES,
    _EXPORT_MAX_ENTRY_BYTES,
    _EXPORT_MAX_NESTED_BYTES,
    _EXPORT_MAX_RATIO,
    _EXPORT_MAX_TOTAL_BYTES,
    _OLE2_MAGIC,
    MAX_ZIP_SCAN_DEPTH,
)
from sandbox_mcp.export_checks.refusing import ExportRefused, refusal_of, refusing_on
from sandbox_mcp.export_checks.tar_audit import BLOCKED, UNREADABLE_TAR, TarAudit, extension, looks_packed
from sandbox_mcp.office.audit.archives import audit_ooxml_zip_stream
from sandbox_mcp.office.audit.flat_odf import looks_like_flat_odf_bytes, stream_looks_like_flat_odf
from sandbox_mcp.office.audit.odf_files import audit_odf_flat_xml
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer

_NOT_OOXML = "file is not a valid OOXML package"
_UNREADABLE = "workbook export blocked: unreadable or oversized compressed archive ({})"


class ArchiveAudit(TarAudit):
    """Universal, O(1)-RAM streaming recursive export auditor covering OOXML, ODF (`.ods`), general ZIPs, `.tar`
    (ustar & v7), `.gz`, `.bz2`, `.xz`, rejecting legacy `.xls`/`.xlsb` and polyglot bytes (H-1, H-2, M-1, M-3, L-4)."""

    def check_archive(self, raw: bytes, *, expect_ooxml: bool, expect_tar: bool = False) -> None:
        self.check_time()
        if self.depth > MAX_ZIP_SCAN_DEPTH:
            self.refuse("nested archive depth exceeds limit")
        if raw.startswith(_OLE2_MAGIC):
            self.refuse(
                "legacy binary Office (.xls/.doc/.ppt) exports are not supported; "
                "save and export as .xlsx/.docx/.pptx instead"
            )
        if _compressed_kind(raw) is not None:
            self._check_compressed(raw, expect_ooxml, expect_tar)
        elif _is_tar_bytes(raw):
            if expect_ooxml:
                self.refuse(_NOT_OOXML)
            self.check_tar(raw)
        elif expect_tar:
            raise ExportRefused(UNREADABLE_TAR)
        elif _is_zip_bytes(raw):
            self._check_zip(raw, expect_ooxml)
        elif looks_like_flat_odf_bytes(raw):
            self._pass_on(audit_odf_flat_xml(raw, deadline=self.deadline, cancel_event=self.cancel_event))
        elif expect_ooxml:
            self.refuse(_NOT_OOXML)

    def _pass_on(self, problem: str | None) -> None:
        if problem:
            raise ExportRefused(problem)

    def _check_zip(self, raw: bytes, expect_ooxml: bool) -> None:
        problem = audit_ooxml_zip_stream(
            raw,
            expect_ooxml=expect_ooxml,
            max_input_bytes=100_000_000,
            max_entries=_EXPORT_MAX_ENTRIES,
            max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
            max_total_bytes=_EXPORT_MAX_TOTAL_BYTES,
            max_ratio=_EXPORT_MAX_RATIO,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
            on_nested=lambda name, data, is_office: refusal_of(self._check_nested, name, data, is_office),
        )
        self._pass_on(problem)

    def _check_nested(self, name: str, data: bytes, expect_ooxml: bool) -> None:
        suffix = extension(name)
        if suffix in _DISALLOWED_BINARY_EXCEL_EXTS:
            self.refuse_binary_excel(suffix)
        expect_tar = suffix in (".tar", ".tgz")
        self.one_deeper().check_archive(data, expect_ooxml=expect_ooxml, expect_tar=expect_tar)

    def _unpack(self, raw: bytes) -> _BoundedDecompressStream:
        kind = _compressed_kind(raw)
        assert kind is not None
        return _BoundedDecompressStream(
            raw,
            kind,
            max_bytes=_EXPORT_MAX_ENTRY_BYTES,
            max_ratio=_EXPORT_MAX_RATIO,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )

    def _check_compressed(self, raw: bytes, expect_ooxml: bool, expect_tar: bool) -> None:
        with (
            refusing_on(ValueError, message=_UNREADABLE),
            refusing_on(TimeoutError, message=BLOCKED),
        ):
            unpacked = self._unpack(raw)
            head = unpacked.read(512)
            if _is_tar_bytes(head):
                if expect_ooxml:
                    self.refuse(_NOT_OOXML)
                self.check_tar_stream(head, unpacked)
            elif expect_tar:
                raise ExportRefused(UNREADABLE_TAR)
            else:
                self._check_unpacked(raw, head, unpacked, expect_ooxml)

    def _check_unpacked(
        self, raw: bytes, head: bytes, unpacked: _BoundedDecompressStream, expect_ooxml: bool
    ) -> None:
        tail = ZipTailBuffer(head)
        is_flat_odf = not expect_ooxml and stream_looks_like_flat_odf(
            head, unpacked, on_chunk=tail.push, deadline=self.deadline, cancel_event=self.cancel_event
        )
        if is_flat_odf:
            head, unpacked = b"", self._unpack(raw)
        if expect_ooxml or is_flat_odf or looks_packed(head):
            room = _EXPORT_MAX_NESTED_BYTES if self.depth >= 1 else _EXPORT_MAX_ENTRY_BYTES
            data = self.read_all(head, unpacked, room, "compressed archive exceeds size limit")
            self.one_deeper().check_archive(data, expect_ooxml=expect_ooxml or is_flat_odf)
            return
        while chunk := unpacked.read(262_144):
            tail.push(chunk)
        if tail.has_eocd():
            self.refuse("compressed file contains hidden ZIP payload")


def _audit_exported_archive(
    raw: bytes,
    expect_ooxml: bool,
    *,
    expect_tar: bool = False,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Why the file may not leave as an Office file or an archive, or None if it may."""
    audit = ArchiveAudit(deadline=deadline, cancel_event=cancel_event)
    return refusal_of(audit.check_archive, raw, expect_ooxml=expect_ooxml, expect_tar=expect_tar)
