from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class SavedHold:
    """Another session's saved files, kept from being cleaned up while we copy them. ``lost`` once that is no longer sure."""

    lost: bool = False


@dataclass
class SaveReport:
    """Outcome of an incremental workspace save pass."""

    state: str = "saved"
    changed: bool = False
    uploaded_blobs: int = 0
    saved_files: int = 0
    saved_bytes: int = 0
    unsaved: list[str] = field(default_factory=list)
    error: str = ""
    warning: str = ""
    elapsed_ms: float = 0.0
    save_seq: int = 0
    manifest_paths: tuple[str, ...] | None = None

    def as_payload(self) -> dict:
        if self.state not in ("partial", "failed"):
            return {}
        out: dict = {"save_state": self.state, "unsaved_files": list(self.unsaved)}
        if self.warning:
            out["save_warning"] = self.warning
        return out


@dataclass
class SessionLease:
    """An active, lease-protected hold on a running session and its sandbox."""

    session: dict
    sandbox: dict
    scope: dict
    lease: dict
    notice: str = ""
    worker: dict | None = None
    health_cached: bool = False
    recovering: bool = False
    synced_labels: frozenset[int] | None = None

    @property
    def session_id(self) -> str:
        return self.session["session_id"]

    @property
    def sandbox_id(self) -> str:
        return self.sandbox["sandbox_id"]

    @property
    def handle(self) -> dict:
        return self.sandbox["handle"]
