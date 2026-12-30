"""How long sessions live and how many there may be. Every value can be set in the environment."""

from __future__ import annotations

import os
from dataclasses import dataclass, field, fields


def _env(name: str, default: float, kind=float):
    return field(default_factory=lambda: kind(os.environ.get(f"CONCLAVE_SANDBOX_{name}", str(default))))


@dataclass
class Limits:
    #: Minutes without use before a session's files are put away and its sandbox destroyed.
    idle_minutes: float = _env("IDLE_MINUTES", 15)
    #: The same for monitors, grids and other background runs, whose files are not kept.
    background_idle_minutes: float = _env("BACKGROUND_IDLE_MINUTES", 2)
    #: The same for subagents, whose files are kept until their task ends.
    sub_idle_minutes: float = _env("SUB_IDLE_MINUTES", 15)
    #: A command left running in the background holds the sandbox this long after the last use, at most.
    job_minutes: float = _env("JOB_MINUTES", 120)
    #: The oldest a sandbox may get. It must end before the Kubernetes claim does (CONCLAVE_SANDBOX_MAX_HOURS).
    max_age_hours: float = field(
        default_factory=lambda: float(
            os.environ.get("CONCLAVE_SANDBOX_MAX_AGE_HOURS")
            or max(0.5, float(os.environ.get("CONCLAVE_SANDBOX_MAX_HOURS", "8")) - 0.75)
        )
    )
    #: Sandboxes in use at once, overall and per person. Background runs get at most half of them.
    max_total: int = _env("MAX_TOTAL", 6, int)
    max_per_person: int = _env("MAX_PER_PERSON", 3, int)
    #: Subagents have limits of their own, per person and per run, and never use up a person's conversations.
    max_sub_per_person: int = _env("MAX_SUB_PER_PERSON", 3, int)
    max_sub_per_root: int = _env("MAX_SUB_PER_ROOT", 3, int)
    #: Clean sandboxes with Python already started, kept waiting for the next session.
    pool_size: int = _env("POOL_SIZE", 1, int)
    pool_minutes: float = _env("POOL_MINUTES", 60)
    #: Files kept for a session across steps, crashes, evictions, and pauses.
    retention_days: float = _env("RETENTION_DAYS", 7)
    snapshot_max_bytes: int = _env("SNAPSHOT_MAX_BYTES", 250_000_000, int)
    snapshot_max_file_bytes: int = _env("SNAPSHOT_MAX_FILE_BYTES", 150_000_000, int)
    #: Periodic mid-step saving and file stability / retry / garbage-collection settings.
    save_interval_seconds: float = _env("SAVE_INTERVAL_SECONDS", 3.0)
    save_settle_seconds: float = _env("SAVE_SETTLE_SECONDS", 0.35)
    save_retries: int = _env("SAVE_RETRIES", 3, int)
    blob_gc_seconds: float = _env("BLOB_GC_SECONDS", 60.0)
    #: Seconds a call waits for a free sandbox, and for its turn, before it answers with a plain message.
    queue_wait: float = _env("QUEUE_WAIT_SECONDS", 45)
    busy_wait: float = _env("BUSY_WAIT_SECONDS", 30)
    #: How long a crashed server's claims last.
    lease_seconds: float = _env("LEASE_SECONDS", 30)
    switch_seconds: float = _env("SWITCH_SECONDS", 180)
    #: When there is no room, an idle session gives up its sandbox after this long: your own first, then anyone's.
    yield_own_minutes: float = _env("YIELD_OWN_MINUTES", 2)
    yield_other_minutes: float = _env("YIELD_OTHER_MINUTES", 5)
    #: Seconds between rounds of clean-up.
    upkeep_seconds: float = _env("UPKEEP_SECONDS", 20)
    #: Seconds a supervisor waits without server contact (cell or upkeep ping) before ending itself and wiping local state.
    #: Longer than a normal server restart, shorter than idle_minutes so an abandoned server cannot hold user memory.
    supervisor_quiet_seconds: float = _env("SUPERVISOR_QUIET_SECONDS", 180)
    #: Seconds a sandbox may remain unreachable (unknown health due to API/network errors) before giving up as lost.
    health_unknown_seconds: float = _env("HEALTH_UNKNOWN_SECONDS", 300)
    #: Seconds a recently verified healthy sandbox may skip pre-call remote health probes (auto-recovers on error).
    health_cache_seconds: float = _env("HEALTH_CACHE_SECONDS", 15.0)

    def with_(self, **changes: float) -> Limits:
        return Limits(**{f.name: changes.get(f.name, getattr(self, f.name)) for f in fields(self)})
