from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime


@dataclass(frozen=True, slots=True)
class SaveInfo:
    """Typed snapshot/save metadata fetched for ``save_workspace`` so unfetched columns cannot silently read as None."""

    session_id: str
    space_id: str
    epoch: int
    state: str
    sandbox_id: str | None
    background: bool
    has_jobs: bool
    save_seq: int
    save_state: str
    save_error: str
    unsaved_files: list[str]
    snapshot_uri: str | None
    snapshot_sha: str | None
    snapshot_bytes: int
    snapshot_files: int
    snapshot_manifest: dict[str, dict]
    workspace_mark: str = ""
    other_active_leases: bool = False


@dataclass(frozen=True, slots=True)
class LiveWorker:
    """Every live sandbox with a running supervisor, for server-wide heartbeating."""

    sandbox_id: str
    status: str
    handle: dict
    workspace_mark: str
    generation: int
    control_key: str
    session_id: str | None
    snapshot_uri: str | None
    snapshot_sha: str | None
    snapshot_files: int
    unreachable_since: datetime | None = None


@dataclass(frozen=True, slots=True)
class GcBlob:
    session_id: str
    sha256: str
    uri: str


@dataclass(frozen=True, slots=True)
class GcManifest:
    session_id: str
    uri: str


@dataclass(frozen=True, slots=True)
class WarmWorker:
    sandbox_id: str
    handle: dict
    generation: int
    control_key: str


@dataclass(frozen=True, slots=True)
class CellRecord:
    cell_ref: str
    code: str
