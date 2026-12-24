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
    #: Clean sandboxes with Python already started, kept waiting for the next session.
    pool_size: int = _env("POOL_SIZE", 1, int)
    pool_minutes: float = _env("POOL_MINUTES", 60)
    #: Files kept for a session that isn't running.
    retention_days: float = _env("RETENTION_DAYS", 7)
    snapshot_max_bytes: int = _env("SNAPSHOT_MAX_BYTES", 50_000_000, int)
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

    def with_(self, **changes: float) -> Limits:
        return Limits(**{f.name: changes.get(f.name, getattr(self, f.name)) for f in fields(self)})
