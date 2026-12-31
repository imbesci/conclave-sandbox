from __future__ import annotations

from typing import Literal

from sandbox_mcp.export_checks.decompression import _BoundedDecompressStream
from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes, _is_zip_bytes
from sandbox_mcp.export_checks.limits import _EXPORT_MAX_NESTED_BYTES
from sandbox_mcp.export_checks.refusing import refusing_on
from sandbox_mcp.export_checks.scan_base import REFUSED, TOO_LARGE
from sandbox_mcp.export_checks.tar_members import _read_bounded_single_copy
from sandbox_mcp.export_checks.tar_scan import TarScan
from sandbox_mcp.export_checks.zip_scan import ZipScan

type Compression = Literal["gzip", "bz2", "xz"]

_UNREADABLE = "export refused: unreadable or oversized compressed archive ({})"


class CompressedScan(ZipScan, TarScan):
    """Searches what a gzip, bz2 or xz file unpacks to."""

    def check_compressed(self, data: bytes, kind: Compression) -> None:
        room = self.room_for_one()
        if room <= 0:
            self.refuse(TOO_LARGE)
        with (
            refusing_on(ValueError, message=_UNREADABLE),
            refusing_on(TimeoutError, message=REFUSED),
        ):
            unpacked = self._unpack(data, kind, room, strict_polyglot=self.strict_polyglot)
            self._check_unpacked(data, kind, unpacked, room)
            if not self.strict_polyglot and unpacked.trailing_offset is not None:
                self.one_deeper().check_payload(data[unpacked.trailing_offset :])

    def _unpack(
        self, data: bytes, kind: Compression, max_bytes: int, *, strict_polyglot: bool
    ) -> _BoundedDecompressStream:
        return _BoundedDecompressStream(
            data,
            kind,
            max_bytes=max_bytes,
            max_ratio=self.max_ratio,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
            strict_polyglot=strict_polyglot,
        )

    def _check_unpacked(
        self, data: bytes, kind: Compression, unpacked: _BoundedDecompressStream, room: int
    ) -> None:
        head = unpacked.read(512)
        if _is_tar_bytes(head):
            self.check_tar_stream(head, unpacked, scans_padding=True)
        elif head[:4] == b"PK\x03\x04" or _compressed_kind(head) is not None:
            self._check_packed_inside(head, unpacked, room)
        else:
            size, has_zip_end = self.check_plain_stream(head, unpacked, room)
            if has_zip_end:
                self._check_hidden_zip(data, kind, size)

    def _check_packed_inside(self, head: bytes, unpacked: _BoundedDecompressStream, room: int) -> None:
        inner = _read_bounded_single_copy(
            head,
            unpacked,
            cap=min(_EXPORT_MAX_NESTED_BYTES, room) if self.depth >= 1 else room,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )
        if inner is None:
            self.refuse(TOO_LARGE)
        self.budget.bytes -= len(inner)
        self.one_deeper().check_payload(inner)

    def _check_hidden_zip(self, data: bytes, kind: Compression, size: int) -> None:
        if self.strict_polyglot:
            self.refuse("compressed file contains hidden ZIP payload")
        if size > _EXPORT_MAX_NESTED_BYTES:
            return
        inner = self._unpack(data, kind, size, strict_polyglot=False).read(size + 1)
        if _is_zip_bytes(inner):
            self.one_deeper().check_whole_zip(inner)
