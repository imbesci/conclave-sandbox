"""The search for secrets in a file that is about to leave the sandbox, whatever the file is."""

from __future__ import annotations

import zipfile

from sandbox_mcp.export_checks.compressed_scan import CompressedScan
from sandbox_mcp.export_checks.file_kinds import _compressed_kind, _is_tar_bytes, _is_zip_bytes
from sandbox_mcp.export_checks.refusing import refusal_of


class ExportScan(CompressedScan):
    """Universal streaming recursive DLP scanner for exports & deliverables: handles EOCD/prefixed ZIPs,
    gzip, bz2, xz, ustar & v7 tarballs, nested OOXML embeddings, UTF-32/UTF-16, XML entities, full tar metadata
    scanning, and rejects trailing polyglot data on exports (while scanning trailing bytes on snapshots, L-4)."""

    def check_payload(self, data: bytes) -> None:
        self.check_time()
        self.check_depth()
        self.check_text(data)
        kind = _compressed_kind(data)
        if kind is not None:
            self.check_compressed(data, kind)
        elif _is_tar_bytes(data):
            self.check_tar(data)
        elif _is_zip_bytes(data):
            self.check_zip(data, self.zip_bounds(data))


def scan_payload(data: bytes, scan: ExportScan | None = None) -> str | None:
    """Why the file may not leave, or None if it may."""
    return refusal_of((scan or ExportScan()).check_payload, data)


def scan_zip(archive: bytes, scan: ExportScan | None = None) -> str | None:
    """The same for a file that must be a ZIP, such as an Office file."""
    return refusal_of((scan or ExportScan()).check_whole_zip, archive)


def scan_opened_zip(
    archive: bytes,
    parts: dict[str, bytes],
    entries: list[zipfile.ZipInfo],
    comment: bytes,
    scan: ExportScan | None = None,
) -> str | None:
    """The same for a ZIP whose parts were already read and verified, so that it is not opened and unpacked twice."""
    scan = scan or ExportScan()

    def check() -> None:
        scan.check_time()
        scan.check_depth()
        scan.check_text(archive)
        scan.check_opened_zip(parts, entries, comment)

    return refusal_of(check)
