from __future__ import annotations

import json
import time
from collections.abc import Awaitable, Callable
from dataclasses import dataclass, field
from datetime import UTC, datetime

from sandbox_mcp.sessions.models import SaveReport, SessionLease
from sandbox_mcp.store.models import SaveInfo


@dataclass
class SaveJob:
    """A request to save the files of a session."""

    session_id: str
    sandbox_id: str
    handle: dict
    held: SessionLease | None = None
    interim: bool = False
    own_paths: set[str] | None = None
    on_progress: Callable[[], Awaitable[None]] | None = None
    started: float = field(default_factory=time.perf_counter)

    @property
    def lease_id(self) -> str | None:
        return self.held.lease.get("lease_id") if self.held else None

    def report(self, state: str, **about) -> SaveReport:
        elapsed_ms = round((time.perf_counter() - self.started) * 1000, 2)
        return SaveReport(state=state, elapsed_ms=elapsed_ms, **about)


@dataclass
class SavePass:
    """One try to save: what was saved before (`info`, `known`), what was found, and what is saved now (`files`)."""

    job: SaveJob
    info: SaveInfo
    known: dict[str, dict] = field(init=False)
    scan: dict = field(default_factory=dict)
    files: dict[str, dict] = field(default_factory=dict)
    to_store: dict[str, dict] = field(default_factory=dict)
    stored_blobs: dict[str, str] = field(default_factory=dict)
    uploaded_blobs: int = 0
    unstable: set[str] = field(default_factory=set)
    over_limit: dict[str, str] = field(default_factory=dict)
    storage_errors: dict[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        self.known = dict(self.info.snapshot_manifest)

    @property
    def others_may_write(self) -> bool:
        return bool(self.job.interim or self.info.other_active_leases or self.info.has_jobs)

    @property
    def has_changes(self) -> bool:
        return bool(self.scan["changed"] or self.scan["deleted"] or self.scan["over_limit"])

    @property
    def next_seq(self) -> int:
        return self.info.save_seq + 1

    def keep_known(self, path: str) -> None:
        """Keep the last complete copy of a file that could not be saved now."""
        if path in self.known:
            self.files[path] = self.known[path]

    def reasons(self) -> dict[str, str]:
        """Why each file that is not saved is not. A file that others may still write to is no problem."""
        changing = (
            {} if self.others_may_write else dict.fromkeys(self.unstable, "file kept changing while saving")
        )
        return {**changing, **self.over_limit, **self.storage_errors}

    def manifest(self) -> bytes:
        document = {
            "version": 1,
            "session_id": self.job.session_id,
            "space_id": self.info.space_id,
            "epoch": self.info.epoch,
            "seq": self.next_seq,
            "saved_at": datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "files": self.files,
            "unsaved": sorted(self.reasons()),
        }
        return json.dumps(document, sort_keys=True, separators=(",", ":")).encode("utf-8")

    def report(self, state: str, **about) -> SaveReport:
        return self.job.report(state, **{"save_seq": self.info.save_seq, **about})

    def report_as_before(self, state: str, **about) -> SaveReport:
        """A report in which the files that were saved before are still the saved ones."""
        return self.report(
            state,
            uploaded_blobs=self.uploaded_blobs,
            saved_files=len(self.known),
            saved_bytes=self.info.snapshot_bytes,
            **about,
        )
