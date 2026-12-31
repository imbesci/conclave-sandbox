"""The archive being audited, how far to read into it, and which package it looks like."""

from __future__ import annotations

import threading
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from sandbox_mcp.office.audit.streams import _BoundedZipStream


@dataclass(frozen=True)
class ScanLimits:
    max_entry_bytes: int
    max_total_bytes: int
    deadline: float | None = None
    cancel_event: threading.Event | None = None

    def stream(
        self,
        raw: Any,
        *,
        budget: list[int] | None = None,
        prefix: bytes = b"",
        max_entry_bytes: int | None = None,
    ) -> _BoundedZipStream:
        """Read one entry with the entry size, the time and the cancellation of this audit."""
        return _BoundedZipStream(
            raw,
            max_entry_bytes=self.max_entry_bytes if max_entry_bytes is None else max_entry_bytes,
            budget=budget,
            prefix=prefix,
            deadline=self.deadline,
            cancel_event=self.cancel_event,
        )


@dataclass
class PackageScan:
    zf: zipfile.ZipFile
    limits: ScanLimits
    on_nested: Callable[[str, bytes, bool], str | None] | None
    infos: list[zipfile.ZipInfo]
    info_by_low: dict[str, zipfile.ZipInfo] = field(default_factory=dict)
    has_ci_dupe: str | None = None

    def index_entries(self) -> str | None:
        """List the entries by lower-case name. An exact duplicate is refused at once."""
        exact_seen: set[str] = set()
        for info in self.infos:
            if info.filename in exact_seen:
                return f"workbook export blocked: unreadable or unsafe archive (duplicate entry: {info.filename})"
            exact_seen.add(info.filename)
            low = info.filename.lower()
            if low in self.info_by_low and self.has_ci_dupe is None:
                self.has_ci_dupe = info.filename
            self.info_by_low[low] = info
        return None

    @property
    def looks_ooxml(self) -> bool:
        return "[content_types].xml" in self.info_by_low or any(
            p in ("xl/workbook.xml", "xl/workbook.bin", "word/document.xml", "ppt/presentation.xml")
            or (p.startswith(("xl/", "word/", "ppt/", "_rels/")) and p.endswith((".xml", ".rels")))
            for p in self.info_by_low
        )

    @property
    def looks_odf(self) -> bool:
        return "meta-inf/manifest.xml" in self.info_by_low or (
            "mimetype" in self.info_by_low and "content.xml" in self.info_by_low
        )
