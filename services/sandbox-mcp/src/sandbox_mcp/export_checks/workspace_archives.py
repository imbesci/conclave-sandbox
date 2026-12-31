from __future__ import annotations

import hashlib
import posixpath
import tarfile
import threading
import zlib

from sandbox_mcp.export_checks.decompression import _BoundedDecompressStream
from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes
from sandbox_mcp.export_checks.payload_scan import ExportScan
from sandbox_mcp.export_checks.refusing import ExportRefused, refusing_on
from sandbox_mcp.export_checks.scan_base import REFUSED
from sandbox_mcp.export_checks.stream_scanner import StreamScanner
from sandbox_mcp.export_checks.streams import _PrefixStream
from sandbox_mcp.export_checks.tar_guard import TarGuard
from sandbox_mcp.export_checks.tar_headers import _TarHeaderGuardAbort, padded_size
from sandbox_mcp.export_checks.tar_members import _validate_tar_member_and_meta, chunks_after
from sandbox_mcp.office.limits import MAX_ARCHIVE_ENTRIES, MAX_ARCHIVE_ENTRY_BYTES, MAX_ARCHIVE_TOTAL_BYTES

MAX_SNAPSHOT_MEMBERS = MAX_ARCHIVE_ENTRIES
MAX_SNAPSHOT_FILE_BYTES = MAX_ARCHIVE_ENTRY_BYTES
MAX_SNAPSHOT_TOTAL_BYTES = MAX_ARCHIVE_TOTAL_BYTES
_MAX_SNAPSHOT_RATIO = 10_000
_UNREADABLE = "export refused: unreadable snapshot archive"


class SnapshotScan:
    """The search for secrets in a snapshot of a workspace, and the digest of the files in it."""

    def __init__(self, scan: ExportScan) -> None:
        self.scan = scan
        self.total_bytes = 0
        self._files: list[tuple[str, int, str]] = []

    def digest(self) -> str:
        digest = hashlib.sha256()
        for name, size, file_digest in sorted(self._files):
            digest.update(f"{name}\0{size}\0{file_digest}\n".encode("utf-8", errors="surrogateescape"))
        return "sha256:" + digest.hexdigest()

    def check(self, archive: bytes) -> None:
        self.scan.check_time()
        self.scan.check_text(archive)
        if _compressed_kind(archive) != "gzip":
            raise ExportRefused(_UNREADABLE)
        with (
            refusing_on(tarfile.TarError, zlib.error, EOFError, OSError, message=_UNREADABLE),
            refusing_on(_TarHeaderGuardAbort, TimeoutError, message=REFUSED),
        ):
            try:
                self._check_tar(self._unpacked(archive))
            except ValueError as exc:
                reason = str(exc)
                if "size limit" in reason or "ratio" in reason or "too many" in reason:
                    self.scan.refuse(reason)
                raise ExportRefused(_UNREADABLE) from exc

    def _unpacked(self, archive: bytes) -> _PrefixStream:
        scan = self.scan
        unpacked = _BoundedDecompressStream(
            archive,
            "gzip",
            max_bytes=MAX_SNAPSHOT_TOTAL_BYTES + MAX_SNAPSHOT_MEMBERS * 1024 + 65_536,
            max_ratio=_MAX_SNAPSHOT_RATIO,
            deadline=scan.deadline,
            cancel_event=scan.cancel_event,
        )
        head = unpacked.read(512)
        if not _is_tar_bytes(head):
            raise ExportRefused(_UNREADABLE)
        return _PrefixStream(
            head,
            unpacked,
            deadline=scan.deadline,
            cancel_event=scan.cancel_event,
            guard=TarGuard(max_entries=MAX_SNAPSHOT_MEMBERS, max_entry_bytes=MAX_SNAPSHOT_FILE_BYTES),
            scanner=StreamScanner(extra_regex=scan.extra_regex, reads_start=False),
        )

    def _check_tar(self, stream: _PrefixStream) -> None:
        checked_to = 0
        with tarfile.open(fileobj=stream, mode="r|") as tar:
            for member in tar:
                self._check_member(member, stream.slice_range(checked_to, member.offset_data))
                file = tar.extractfile(member) if member.isfile() else None
                checked_to = member.offset_data
                if file is not None:
                    self._check_file(member, file)
                    checked_to += padded_size(member.size)
            tar_end = tar.offset
        self.scan.check_text(stream.tail_from(checked_to))
        if any(chunk.lstrip(b"\x00") for chunk in chunks_after(stream, tar_end)):
            self.scan.refuse("trailing data after snapshot archive")

    def _check_member(self, member: tarfile.TarInfo, before: bytes | None) -> None:
        scan = self.scan
        scan.check_time()
        scan.budget.entries -= 1
        if scan.budget.entries < 0:
            scan.refuse("snapshot contains too many files")
        blocked = _validate_tar_member_and_meta(
            member,
            before,
            prefix="export refused",
            dlp_extra_regex=scan.extra_regex,
            deadline=scan.deadline,
            cancel_event=scan.cancel_event,
        )
        if blocked:
            raise ExportRefused(blocked)
        path = posixpath.normpath(member.name)
        if member.name.startswith("/") or path == ".." or path.startswith("../"):
            scan.refuse("snapshot contains unsafe path")
        if member.isfile() and member.size > MAX_SNAPSHOT_FILE_BYTES:
            scan.refuse("snapshot member exceeds size limit")
        if member.isfile() and scan.budget.bytes < 0:
            scan.refuse("snapshot exceeds decompressed size limit")

    def _check_file(self, member: tarfile.TarInfo, file) -> None:
        room = min(MAX_SNAPSHOT_FILE_BYTES, self.scan.budget.bytes)
        data = file.read(room + 1)
        if len(data) > room:
            self.scan.refuse("snapshot exceeds decompressed size limit")
        self.scan.budget.bytes -= len(data)
        self.total_bytes += len(data)
        self.scan.one_deeper().check_payload(data)
        self._files.append((posixpath.normpath(member.name), len(data), hashlib.sha256(data).hexdigest()))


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
    snapshot = SnapshotScan(
        ExportScan(
            extra_regex=extra_regex,
            max_ratio=_MAX_SNAPSHOT_RATIO,
            deadline=deadline,
            cancel_event=cancel_event,
            strict_polyglot=False,
        )
    )
    try:
        snapshot.check(archive)
    except ExportRefused as exc:
        return str(exc), "", 0
    return None, snapshot.digest(), snapshot.total_bytes
