from __future__ import annotations

import io
import posixpath
import tarfile
import threading
from copy import copy
from dataclasses import dataclass
from typing import Any, NoReturn, Self

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes
from sandbox_mcp.export_checks.limits import (
    _ARCHIVE_EXPORT_EXTS,
    _DISALLOWED_BINARY_EXCEL_EXTS,
    _EXPORT_MAX_ENTRIES,
    _EXPORT_MAX_ENTRY_BYTES,
    _EXPORT_MAX_NESTED_BYTES,
    _EXPORT_MAX_TOTAL_BYTES,
    _OLE2_MAGIC,
    _OOXML_EXPORT_EXTS,
    MAX_ZIP_SCAN_DEPTH,
)
from sandbox_mcp.export_checks.refusing import ExportRefused, refusing_on
from sandbox_mcp.export_checks.streams import _PrefixStream
from sandbox_mcp.export_checks.tar_guard import TarGuard
from sandbox_mcp.export_checks.tar_headers import _precheck_tar_bytes, _TarHeaderGuardAbort
from sandbox_mcp.export_checks.tar_members import (
    _read_bounded_single_copy,
    _validate_tar_member_and_meta,
    bytes_before_member,
    chunks_after,
    end_of_member,
    hides_zip,
)
from sandbox_mcp.office.audit.flat_odf import stream_looks_like_flat_odf
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer

BLOCKED = "workbook export blocked: {}"
UNREADABLE_TAR = "workbook export blocked: unreadable tar archive"
_NESTED_TOO_LARGE = "nested archive member exceeds size limit"


def extension(name: str) -> str:
    return posixpath.splitext(name.rstrip(". "))[1].lower()


def looks_packed(head: bytes) -> bool:
    """Whether a file with this start is an archive or a legacy Office file."""
    is_archive = head[:4] == b"PK\x03\x04" or _compressed_kind(head) is not None
    return is_archive or head.startswith(_OLE2_MAGIC)


@dataclass
class TarBudget:
    entries: int = _EXPORT_MAX_ENTRIES
    bytes: int = _EXPORT_MAX_TOTAL_BYTES

    def spend(self, size: int) -> None:
        self.bytes -= size

    def check(self) -> None:
        if self.bytes < 0:
            raise ExportRefused(BLOCKED.format("archive exceeds decompressed size limit"))


@dataclass
class TarAudit:
    """Audit every member of a seekable or streaming tar archive in O(1) RAM (H-1, M-1, M-3, L-4)."""

    depth: int = 0
    deadline: float | None = None
    cancel_event: threading.Event | None = None

    def check_archive(self, raw: bytes, *, expect_ooxml: bool, expect_tar: bool = False) -> None:
        raise NotImplementedError

    def one_deeper(self) -> Self:
        """The same audit, for something that is packed inside this."""
        deeper = copy(self)
        deeper.depth += 1
        return deeper

    def refuse(self, reason: str) -> NoReturn:
        raise ExportRefused(BLOCKED.format(reason))

    def refuse_binary_excel(self, suffix: str) -> NoReturn:
        self.refuse(f"binary Excel ({suffix}) exports are not supported; save and export as .xlsx instead")

    def check_time(self) -> None:
        _check_server_abort(self.deadline, self.cancel_event)

    def check_tar(self, raw: bytes) -> None:
        problem = _precheck_tar_bytes(
            raw,
            max_entries=_EXPORT_MAX_ENTRIES,
            max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )
        if problem:
            self.refuse(problem)
        with (
            refusing_on(tarfile.TarError, EOFError, OSError, message=UNREADABLE_TAR),
            refusing_on(TimeoutError, message=BLOCKED),
            tarfile.open(fileobj=io.BytesIO(raw), mode="r:") as tar,
        ):
            members_end = self._check_members(tar, data=raw)
            if hides_zip(raw[members_end:]):
                self.refuse("archive contains hidden ZIP payload in tar metadata")
            if raw[tar.offset :].lstrip(b"\x00"):
                self.refuse("trailing data after tar archive")

    def check_tar_stream(self, head: bytes, rest: Any) -> int:
        """Check a tar that can only be read once, from its first bytes `head` on. Returns its size."""
        stream = _PrefixStream(
            head,
            rest,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
            guard=TarGuard(max_entries=_EXPORT_MAX_ENTRIES, max_entry_bytes=_EXPORT_MAX_ENTRY_BYTES),
        )
        with refusing_on(_TarHeaderGuardAbort, message=BLOCKED):
            members_end, tar_end = self._read_tar_stream(stream)
            if hides_zip(stream.tail_from(members_end)):
                self.refuse("archive contains hidden ZIP payload in tar metadata")
            if any(chunk.lstrip(b"\x00") for chunk in chunks_after(stream, tar_end)):
                self.refuse("trailing data after tar archive")
        return stream.total_read

    def _read_tar_stream(self, stream: _PrefixStream) -> tuple[int, int]:
        """Check the members, and tell where the last one ends and where the tar itself ends."""
        try:
            with tarfile.open(fileobj=stream, mode="r|") as tar:
                return self._check_members(tar, stream=stream), tar.offset
        except TimeoutError:
            raise
        except (tarfile.TarError, EOFError, OSError) as exc:
            raise ExportRefused(UNREADABLE_TAR) from exc

    def _check_members(
        self, tar: tarfile.TarFile, *, stream: _PrefixStream | None = None, data: bytes | None = None
    ) -> int:
        if self.depth > MAX_ZIP_SCAN_DEPTH:
            self.refuse("nested archive depth exceeds limit")
        budget = TarBudget()
        checked_to = 0
        for member in tar:
            self.check_time()
            budget.entries -= 1
            if budget.entries < 0:
                self.refuse("archive contains too many entries")
            before = bytes_before_member(member, checked_to, stream, data)
            problem = _validate_tar_member_and_meta(member, before, prefix="workbook export blocked")
            if problem:
                raise ExportRefused(problem)
            checked_to = end_of_member(member)
            if member.isfile():
                self._check_member(tar, member, budget, can_read_again=data is not None)
        return checked_to

    def _check_member(
        self,
        tar: tarfile.TarFile,
        member: tarfile.TarInfo,
        budget: TarBudget,
        *,
        can_read_again: bool,
    ) -> None:
        budget.check()
        room = min(_EXPORT_MAX_ENTRY_BYTES, budget.bytes)
        file = tar.extractfile(member)
        if file is None:
            return
        suffix = extension(member.name)
        if suffix in _DISALLOWED_BINARY_EXCEL_EXTS:
            self.refuse_binary_excel(suffix)
        head = file.read(512)
        budget.spend(len(head))
        budget.check()
        is_office = suffix in _OOXML_EXPORT_EXTS
        if _is_tar_bytes(head) and not is_office:
            size = self.one_deeper().check_tar_stream(head, file)
            budget.spend(max(0, size - len(head)))
            budget.check()
            return
        is_known = is_office or suffix in _ARCHIVE_EXPORT_EXTS
        nested_room = min(_EXPORT_MAX_NESTED_BYTES, room)
        is_flat_odf = False
        if not is_known:
            is_flat_odf, skipped = self._look_for_flat_odf(head, file, nested_room - len(head))
            budget.spend(len(skipped))
            head += skipped
        if is_known or is_flat_odf or looks_packed(head):
            packed = self.read_all(head, file, nested_room, _NESTED_TOO_LARGE)
            budget.spend(max(0, len(packed) - len(head)))
            expect_tar = suffix in (".tar", ".tgz")
            self.one_deeper().check_archive(packed, expect_ooxml=is_office, expect_tar=expect_tar)
            return
        size, has_zip_end = self._read_plain_member(head, file, budget)
        if not has_zip_end:
            return
        if not can_read_again or size > _EXPORT_MAX_NESTED_BYTES:
            self.refuse("archive member contains hidden ZIP payload")
        again = tar.extractfile(member)
        if again is not None:
            hidden = again.read(_EXPORT_MAX_NESTED_BYTES)
            self.one_deeper().check_archive(hidden, expect_ooxml=False)

    def _look_for_flat_odf(self, head: bytes, file: Any, room: int) -> tuple[bool, bytes]:
        """Whether this is an OpenDocument file in one XML text, and what had to be read to know it."""
        skipped = bytearray()

        def keep(chunk: bytes) -> None:
            skipped.extend(chunk)
            if len(skipped) > room:
                raise ValueError(_NESTED_TOO_LARGE)

        with refusing_on(ValueError, message=BLOCKED):
            is_flat_odf = stream_looks_like_flat_odf(
                head, file, on_chunk=keep, deadline=self.deadline, cancel_event=self.cancel_event
            )
        return is_flat_odf, bytes(skipped)

    def read_all(self, head: bytes, file: Any, room: int, too_large: str) -> bytes:
        data = _read_bounded_single_copy(
            head, file, cap=room, deadline=self.deadline, cancel_event=self.cancel_event
        )
        if data is None:
            self.refuse(too_large)
        return data

    def _read_plain_member(self, head: bytes, file: Any, budget: TarBudget) -> tuple[int, bool]:
        tail = ZipTailBuffer(head)
        size = len(head)
        while True:
            self.check_time()
            chunk = file.read(262_144)
            if not chunk:
                return size, tail.has_eocd()
            size += len(chunk)
            budget.spend(len(chunk))
            if size > _EXPORT_MAX_ENTRY_BYTES:
                self.refuse("archive exceeds decompressed size limit")
            budget.check()
            tail.push(chunk)
