"""How long sessions live and how many there may be. Every value can be set in the environment."""

from __future__ import annotations

import os
from dataclasses import dataclass, field, fields


def _env(name: str, default: float, kind=float):
    return field(default_factory=lambda: kind(os.environ.get(f"CONCLAVE_SANDBOX_{name}", str(default))))


@dataclass
class Limits:
    idle_minutes: float = _env("IDLE_MINUTES", 15)
    background_idle_minutes: float = _env("BACKGROUND_IDLE_MINUTES", 2)
    sub_idle_minutes: float = _env("SUB_IDLE_MINUTES", 15)
    job_minutes: float = _env("JOB_MINUTES", 120)
    max_age_hours: float = field(
        default_factory=lambda: float(
            os.environ.get("CONCLAVE_SANDBOX_MAX_AGE_HOURS")
            or max(0.5, float(os.environ.get("CONCLAVE_SANDBOX_MAX_HOURS", "8")) - 0.75)
        )
    )
    max_total: int = _env("MAX_TOTAL", 6, int)
    max_per_person: int = _env("MAX_PER_PERSON", 3, int)
    max_sub_per_person: int = _env("MAX_SUB_PER_PERSON", 3, int)
    max_sub_per_root: int = _env("MAX_SUB_PER_ROOT", 3, int)
    pool_size: int = _env("POOL_SIZE", 1, int)
    pool_minutes: float = _env("POOL_MINUTES", 60)
    retention_days: float = _env("RETENTION_DAYS", 7)
    snapshot_max_bytes: int = _env("SNAPSHOT_MAX_BYTES", 250_000_000, int)
    snapshot_max_file_bytes: int = _env("SNAPSHOT_MAX_FILE_BYTES", 150_000_000, int)
    save_interval_seconds: float = _env("SAVE_INTERVAL_SECONDS", 3.0)
    save_settle_seconds: float = _env("SAVE_SETTLE_SECONDS", 0.35)
    save_retries: int = _env("SAVE_RETRIES", 3, int)
    blob_gc_seconds: float = _env("BLOB_GC_SECONDS", 60.0)
    queue_wait: float = _env("QUEUE_WAIT_SECONDS", 45)
    busy_wait: float = _env("BUSY_WAIT_SECONDS", 30)
    lease_seconds: float = _env("LEASE_SECONDS", 30)
    switch_seconds: float = _env("SWITCH_SECONDS", 180)
    yield_own_minutes: float = _env("YIELD_OWN_MINUTES", 2)
    yield_other_minutes: float = _env("YIELD_OTHER_MINUTES", 5)
    upkeep_seconds: float = _env("UPKEEP_SECONDS", 20)
    supervisor_quiet_seconds: float = _env("SUPERVISOR_QUIET_SECONDS", 180)
    health_unknown_seconds: float = _env("HEALTH_UNKNOWN_SECONDS", 300)
    health_cache_seconds: float = _env("HEALTH_CACHE_SECONDS", 15.0)

    def with_(self, **changes: float) -> Limits:
        return Limits(**{f.name: changes.get(f.name, getattr(self, f.name)) for f in fields(self)})
