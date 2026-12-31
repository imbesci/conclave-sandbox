from __future__ import annotations

import io
import tarfile
from typing import Any

from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes
from sandbox_mcp.export_checks.limits import _EXPORT_MAX_NESTED_BYTES
from sandbox_mcp.export_checks.refusing import ExportRefused, refusing_on
from sandbox_mcp.export_checks.scan_base import REFUSED, ScanBase
from sandbox_mcp.export_checks.stream_scanner import StreamScanner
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
from sandbox_mcp.export_checks.text_streams import _scan_stream_normalized

UNREADABLE_TAR = (tarfile.TarError, EOFError, OSError)
_UNREADABLE = "export refused: unreadable archive"
_HIDDEN_ZIP = "archive contains hidden ZIP payload in tar metadata"
_DATA_AFTER = "trailing data after tar archive"
_TOO_LARGE = "archive exceeds decompressed size limit"


class TarScan(ScanBase):
    """Streaming DLP scan of EVERY byte & member of a seekable or streaming tar archive (H-1, H-4, M-1, M-3)."""

    def check_tar(self, data: bytes) -> None:
        problem = _precheck_tar_bytes(
            data,
            max_entries=self.max_entries,
            max_entry_bytes=self.max_entry_bytes,
            strict_polyglot=self.strict_polyglot,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )
        if problem:
            self.refuse(problem)
        with (
            refusing_on(*UNREADABLE_TAR, message=_UNREADABLE),
            refusing_on(TimeoutError, message=REFUSED),
            tarfile.open(fileobj=io.BytesIO(data), mode="r:") as tar,
        ):
            members_end = self._check_members(tar, data=data)
            if self.strict_polyglot and hides_zip(data[members_end:]):
                self.refuse(_HIDDEN_ZIP)
            rest = data[tar.offset :]
            if rest.lstrip(b"\x00"):
                if self.strict_polyglot:
                    self.refuse(_DATA_AFTER)
                self.one_deeper().check_payload(rest)

    def check_tar_stream(self, head: bytes, rest: Any, *, scans_padding: bool) -> None:
        """Check a tar that can only be read once, from its first bytes `head` on."""
        stream = _PrefixStream(
            head,
            rest,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
            guard=TarGuard(
                max_entries=self.max_entries,
                max_entry_bytes=self.max_entry_bytes,
                strict_polyglot=self.strict_polyglot,
            ),
            scanner=StreamScanner(extra_regex=self.extra_regex, reads_start=False),
        )
        with refusing_on(_TarHeaderGuardAbort, message=REFUSED):
            members_end, tar_end = self._read_tar_stream(stream)
            padding = stream.tail_from(members_end)
            if hides_zip(padding):
                self.refuse(_HIDDEN_ZIP)
            if scans_padding:
                self.check_text(padding)
            if any(self.strict_polyglot and chunk.lstrip(b"\x00") for chunk in chunks_after(stream, tar_end)):
                self.refuse(_DATA_AFTER)

    def _read_tar_stream(self, stream: _PrefixStream) -> tuple[int, int]:
        """Check the members, and tell where the last one ends and where the tar itself ends."""
        try:
            with tarfile.open(fileobj=stream, mode="r|") as tar:
                return self._check_members(tar, stream=stream), tar.offset
        except TimeoutError:
            raise
        except UNREADABLE_TAR as exc:
            raise ExportRefused(_UNREADABLE) from exc

    def _check_members(
        self, tar: tarfile.TarFile, *, stream: _PrefixStream | None = None, data: bytes | None = None
    ) -> int:
        self.check_depth()
        checked_to = 0
        for member in tar:
            self.count_entry("archive")
            blocked = _validate_tar_member_and_meta(
                member,
                bytes_before_member(member, checked_to, stream, data),
                prefix="export refused",
                dlp_extra_regex=self.extra_regex,
                deadline=self.deadline,
                cancel_event=self.cancel_event,
            )
            if blocked:
                raise ExportRefused(blocked)
            checked_to = end_of_member(member)
            if member.isfile():
                self._check_member(tar, member, can_read_again=data is not None)
        return checked_to

    def _check_member(self, tar: tarfile.TarFile, member: tarfile.TarInfo, *, can_read_again: bool) -> None:
        room = self.room_for_one()
        if room < 0:
            self.refuse(_TOO_LARGE)
        file = tar.extractfile(member)
        if file is None:
            return
        head = file.read(512)
        if len(head) > room:
            self.refuse(_TOO_LARGE)
        if _is_tar_bytes(head):
            self.one_deeper().check_tar_stream(head, file, scans_padding=False)
        elif head[:4] == b"PK\x03\x04" or _compressed_kind(head) is not None:
            self._check_packed_member(head, file, room)
        else:
            self._check_plain_member(tar, member, head, file, room, can_read_again=can_read_again)

    def _check_packed_member(self, head: bytes, file: Any, room: int) -> None:
        packed = _read_bounded_single_copy(
            head,
            file,
            cap=min(_EXPORT_MAX_NESTED_BYTES, room),
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )
        if packed is None:
            self.refuse("nested archive member exceeds size limit")
        self.budget.bytes -= len(packed)
        self.one_deeper().check_payload(packed)

    def _check_plain_member(
        self,
        tar: tarfile.TarFile,
        member: tarfile.TarInfo,
        head: bytes,
        file: Any,
        room: int,
        *,
        can_read_again: bool,
    ) -> None:
        size, has_zip_end = self.check_plain_stream(head, file, room)
        if not has_zip_end:
            return
        if can_read_again and size <= _EXPORT_MAX_NESTED_BYTES:
            again = tar.extractfile(member)
            if again is not None:
                self.one_deeper().check_payload(again.read(size))
        elif self.strict_polyglot:
            self.refuse("archive member contains hidden ZIP payload")

    def check_plain_stream(self, head: bytes, rest: Any, room: int) -> tuple[int, bool]:
        """Check a file that is no archive. Returns its size and whether it looks like it ends as a ZIP."""
        blocked, size, has_zip_end = _scan_stream_normalized(
            _PrefixStream(head, rest, keep_tail=0, deadline=self.deadline, cancel_event=self.cancel_event),
            cap=room,
            extra_regex=self.extra_regex,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )
        if blocked:
            raise ExportRefused(blocked)
        self.budget.bytes -= size
        return size, has_zip_end
