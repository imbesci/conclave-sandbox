from __future__ import annotations

import hashlib
from datetime import UTC, datetime

from conclave_mcp_kit import CoreClient
from conclave_mcp_kit.guard import Call

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.store.store import SandboxStore


async def _task_created_iso(core: CoreClient | None, _task_created_cache, call: Call) -> str:
    """Fetch immutable root task creation timestamp so audit trails carry a real date while remaining
    byte-deterministic across retries and separate processes."""
    root_id = call.claims.root_task
    cached = _task_created_cache.get(root_id)
    if cached is not None:
        return cached
    if hasattr(core, "task"):
        try:
            trow = await core.task(root_id)
            raw_ts = trow.get("created_at") if isinstance(trow, dict) else None
            if raw_ts:
                dt = datetime.fromisoformat(str(raw_ts))
                iso = dt.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
                if len(_task_created_cache) >= 2048:
                    _task_created_cache.clear()
                _task_created_cache[root_id] = iso
                return iso
        except Exception:
            pass
    return "2026-01-01T00:00:00Z"


async def _provenance_for(
    core: CoreClient | None,
    store: SandboxStore | None,
    _mem_source_snapshots,
    call: Call,
    *,
    created_iso: str,
    include_sources: bool = True,
    snapshot_key: str | None = None,
) -> tuple[DeliverableProvenance, list[str]]:
    cited: list[str] = []
    if include_sources and hasattr(core, "task_sources"):
        try:
            src_rows = await core.task_sources(call.claims.root_task)
            cited = sorted(
                {
                    f"{r['server']}:{r['object_ref']}"
                    for r in src_rows
                    if r.get("object_ref")
                    and not str(r["object_ref"]).startswith(
                        ("deliverable:", "office:create:", "office:mutate:", "office:error")
                    )
                }
            )
        except Exception:
            cited = []
    live_cited = cited
    embedded_cited = cited
    if include_sources and snapshot_key:
        call_digest = hashlib.sha256(snapshot_key.encode("utf-8")).hexdigest()
        if hasattr(store, "snapshot_sources"):
            try:
                embedded_cited = await store.snapshot_sources(call.claims.root_task, call_digest, cited)
            except Exception:
                embedded_cited = _mem_source_snapshots.setdefault((call.claims.root_task, call_digest), cited)
        else:
            embedded_cited = _mem_source_snapshots.setdefault((call.claims.root_task, call_digest), cited)
    return (
        DeliverableProvenance(
            space_id=call.claims.space,
            epoch=call.claims.epoch,
            task_id=call.claims.task_id,
            root_task_id=call.claims.root_task,
            sources=embedded_cited,
            generated_at=created_iso,
        ),
        live_cited,
    )
