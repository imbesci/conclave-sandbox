from __future__ import annotations

import threading
from copy import copy
from dataclasses import dataclass, field
from typing import NoReturn, Self

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.limits import MAX_ZIP_SCAN_DEPTH
from sandbox_mcp.export_checks.refusing import ExportRefused
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.office.limits import (
    MAX_ARCHIVE_ENTRIES,
    MAX_ARCHIVE_ENTRY_BYTES,
    MAX_ARCHIVE_RATIO,
    MAX_ARCHIVE_TOTAL_BYTES,
)

REFUSED = "export refused: {}"
TOO_LARGE = "deliverable exceeds decompressed size limit"


@dataclass
class ScanBudget:
    """What is left for the whole file, together with everything that is packed inside it."""

    entries: int
    bytes: int


@dataclass
class ScanBase:
    """One search for secrets in a file that is about to leave, and the limits it keeps to.

    The checks return nothing. They raise `ExportRefused` if the file may not leave.
    """

    extra_regex: str = ""
    max_entries: int = MAX_ARCHIVE_ENTRIES
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES
    max_ratio: int = MAX_ARCHIVE_RATIO
    deadline: float | None = None
    cancel_event: threading.Event | None = None
    strict_polyglot: bool = True
    depth: int = 0
    budget: ScanBudget = field(init=False)

    def __post_init__(self) -> None:
        self.budget = ScanBudget(self.max_entries, self.max_total_bytes)

    def check_payload(self, data: bytes) -> None:
        raise NotImplementedError

    def one_deeper(self) -> Self:
        """The same search, for something that is packed inside this. It spends from the same budget."""
        deeper = copy(self)
        deeper.depth += 1
        return deeper

    def refuse(self, reason: str) -> NoReturn:
        raise ExportRefused(REFUSED.format(reason))

    def check_time(self) -> None:
        _check_server_abort(self.deadline, self.cancel_event)

    def check_depth(self) -> None:
        if self.depth > MAX_ZIP_SCAN_DEPTH:
            self.refuse("deliverable archive nesting exceeds limit")

    def check_text(self, data: bytes) -> None:
        blocked = _scan_export_normalized(
            data, extra_regex=self.extra_regex, deadline=self.deadline, cancel_event=self.cancel_event
        )
        if blocked:
            raise ExportRefused(blocked)

    def count_entry(self, archive: str) -> None:
        self.check_time()
        self.budget.entries -= 1
        if self.budget.entries < 0:
            self.refuse(f"{archive} contains too many entries")

    def room_for_one(self) -> int:
        return min(self.max_entry_bytes, self.budget.bytes)
