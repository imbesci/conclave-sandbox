from __future__ import annotations

OPEN = ("waiting", "starting", "ready", "busy", "idle", "saving", "stopped")


RUNNING = ("ready", "busy", "idle")


HOLDS_SANDBOX = ("starting", "ready", "busy", "idle", "saving")


_FOR_CORE = "event_id, task_id, session_id, session_kind, tool as event_kind, sandbox_id, parent_session_id, detail, at as occurred_at"


_CAPACITY_LOCK = 0x5A4D_0001


_UPKEEP_LOCK = 0x5A4D_0002
