from __future__ import annotations

import io
import zipfile
import zlib
from collections.abc import Iterator
from dataclasses import dataclass

from sandbox_mcp.export_checks.credentials import _scan_export
from sandbox_mcp.export_checks.decoded_views import likely_views, scan_views
from sandbox_mcp.export_checks.file_kinds import _is_compressed_or_tar_bytes
from sandbox_mcp.export_checks.limits import (
    _EXPORT_MAX_NESTED_BYTES,
    _SCAN_CHUNK_BYTES,
    _SCAN_OVERLAP_BYTES,
)
from sandbox_mcp.export_checks.refusing import ExportRefused, refusing_on
from sandbox_mcp.export_checks.scan_base import REFUSED, TOO_LARGE, ScanBase
from sandbox_mcp.office.zip_files.checking import (
    iter_verified_zip_chunks,
    validate_zip_pre_open,
    validate_zip_strict_layout,
)
from sandbox_mcp.office.zip_files.end_record import _ZIP_EOCD_SIG, _ZIP_TAIL_SCAN_BYTES, ZipTailBuffer

type ZipEnd = tuple[int, int, int, int, int]

_RATIO_COUNTS_FROM_BYTES = 1_000_000
_UNREADABLE = "export refused: unreadable deliverable archive"


@dataclass
class EntryFacts:
    """What was seen while the entry was read, chunk by chunk."""

    start: bytes = b""
    size: int = 0
    has_markup: bool = False
    has_zeros: bool = False
    has_double_zeros: bool = False
    has_zip_end: bool = False


def _is_archive(start: bytes, has_zip_end: bool) -> bool:
    return start[:4] == b"PK\x03\x04" or _is_compressed_or_tar_bytes(start) or has_zip_end


class ZipScan(ScanBase):
    """Recursively scan all decompressed entries of any ZIP/OOXML archive (including EOCD-prefixed and nested
    ZIP/gzip/bz2/xz payloads) with pre-open entry bounds (H-4), stored/deflate-only methods (H-5), strict layout
    verification (M-5), and UTF-16/UTF-32/entity DLP checks."""

    def check_whole_zip(self, archive: bytes) -> None:
        self.check_time()
        self.check_depth()
        end_record = self.zip_bounds(archive)
        self.check_text(archive)
        self.check_zip(archive, end_record)

    def zip_bounds(self, archive: bytes) -> ZipEnd:
        """Check the size and count of the entries before the archive is opened, and find where its end record is."""
        with refusing_on(ValueError, message=REFUSED):
            return validate_zip_pre_open(archive, max_entries=self.max_entries)

    def check_zip(self, archive: bytes, end_record: ZipEnd) -> None:
        broken = (zipfile.BadZipFile, zlib.error, EOFError, OSError, RuntimeError, NotImplementedError)
        with (
            refusing_on(*broken, message=_UNREADABLE),
            refusing_on(TimeoutError, message=REFUSED),
            zipfile.ZipFile(io.BytesIO(archive)) as opened,
        ):
            self.check_text(opened.comment)
            entries = opened.infolist()
            for entry in entries:
                self._check_entry(archive, opened, entry)
            if self.strict_polyglot:
                with refusing_on(ValueError, message=REFUSED):
                    validate_zip_strict_layout(archive, entries, eocd=end_record)

    def check_opened_zip(
        self, parts: dict[str, bytes], entries: list[zipfile.ZipInfo], comment: bytes
    ) -> None:
        """The same for an archive whose parts were already read and verified."""
        self.check_text(comment)
        with refusing_on(TimeoutError, message=REFUSED):
            for entry in entries:
                self.count_entry("deliverable archive")
                self._check_entry_labels(entry)
                self._check_entry_data(parts[entry.filename])

    def _check_entry_labels(self, entry: zipfile.ZipInfo) -> None:
        self.check_text(entry.filename.encode("utf-8", errors="ignore"))
        self.check_text(entry.comment)
        self.check_text(entry.extra)

    def _check_entry_data(self, data: bytes) -> None:
        if len(data) > self.room_for_one():
            self.refuse(TOO_LARGE)
        self.budget.bytes -= len(data)
        self.check_text(data)
        if _is_archive(data[:512], _ZIP_EOCD_SIG in data[-_ZIP_TAIL_SCAN_BYTES:]):
            if len(data) > _EXPORT_MAX_NESTED_BYTES:
                self.refuse("nested archive entry exceeds size limit")
            self.one_deeper().check_payload(data)

    def _check_entry(self, archive: bytes, opened: zipfile.ZipFile, entry: zipfile.ZipInfo) -> None:
        self.count_entry("deliverable archive")
        if entry.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            self.refuse(f"unsupported ZIP compression method ({entry.compress_type})")
        self._check_entry_labels(entry)
        self._check_entry_size(entry)
        with refusing_on(ValueError, message=REFUSED):
            facts = self._read_entry(archive, entry)
        self.budget.bytes -= facts.size
        if _is_archive(facts.start, facts.has_zip_end):
            if facts.size > _EXPORT_MAX_NESTED_BYTES:
                self.refuse("nested archive entry exceeds size limit")
            with opened.open(entry) as file:
                data = file.read(facts.size)
            self.one_deeper().check_payload(data)
        else:
            self._check_entry_text(opened, entry, facts)

    def _check_entry_size(self, entry: zipfile.ZipInfo) -> None:
        if entry.file_size > self.max_entry_bytes:
            self.refuse("deliverable entry exceeds size limit")
        counts = entry.file_size > _RATIO_COUNTS_FROM_BYTES and entry.compress_size > 0
        if counts and entry.file_size / entry.compress_size > self.max_ratio:
            self.refuse("deliverable archive exceeds compression ratio limit")
        if self.room_for_one() < 0:
            self.refuse(TOO_LARGE)

    def _read_entry(self, archive: bytes, entry: zipfile.ZipInfo) -> EntryFacts:
        facts = EntryFacts()
        tail = ZipTailBuffer()
        previous_end = b""
        for chunk in iter_verified_zip_chunks(
            archive,
            entry,
            chunk_size=_SCAN_CHUNK_BYTES,
            max_entry_bytes=self.max_entry_bytes,
            max_total_remaining=self.budget.bytes,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        ):
            facts.start = facts.start or chunk[:512]
            facts.size += len(chunk)
            facts.has_markup |= b"&" in chunk or b"<" in chunk
            facts.has_zeros |= b"\x00" in chunk
            facts.has_double_zeros |= b"\x00\x00" in previous_end[-1:] + chunk
            blocked = _scan_export(previous_end + chunk, extra_regex=self.extra_regex)
            if blocked:
                raise ExportRefused(blocked)
            previous_end = chunk[-_SCAN_OVERLAP_BYTES:]
            tail.push(chunk)
        facts.has_zip_end = tail.has_eocd()
        return facts

    def _check_entry_text(self, opened: zipfile.ZipFile, entry: zipfile.ZipInfo, facts: EntryFacts) -> None:
        def read_from(start: int) -> Iterator[bytes]:
            with opened.open(entry) as file:
                file.read(start)
                while chunk := file.read(_SCAN_CHUNK_BYTES):
                    yield chunk
                    self.check_time()

        views = likely_views(
            facts.start,
            has_markup=facts.has_markup,
            has_zeros=facts.has_zeros,
            has_double_zeros=facts.has_double_zeros,
        )
        blocked = scan_views(
            views,
            read_from,
            extra_regex=self.extra_regex,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )
        if blocked:
            raise ExportRefused(blocked)
