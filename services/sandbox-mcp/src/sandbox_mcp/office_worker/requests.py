from __future__ import annotations

import os
from typing import Any

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office_worker.actions import _dispatch
from sandbox_mcp.office_worker.errors import _safe_error_message
from sandbox_mcp.office_worker.limits import (
    DEFAULT_WORKER_CPU_S,
    DEFAULT_WORKER_FSIZE_MB,
    DEFAULT_WORKER_MEM_MB,
)


def _run_request_safe(req: dict[str, Any]) -> dict[str, Any]:
    try:
        return _dispatch(req)
    except Exception as exc:
        return {"ok": False, "error": _safe_error_message(exc)}


def _sanitized_worker_env() -> dict[str, str]:
    """Strip ALL Conclave/AWS/DB credentials and bound thread/malloc arenas before spawning a worker (H1, N9)."""
    env: dict[str, str] = {
        "PATH": os.environ.get("PATH", "/usr/bin:/bin"),
        "PYTHONNOUSERSITE": "1",
        "PYTHONDONTWRITEBYTECODE": "1",
        "RAYON_NUM_THREADS": "2",
        "TOKIO_WORKER_THREADS": "2",
        "MALLOC_ARENA_MAX": "2",
        "OMP_NUM_THREADS": "1",
        "CONCLAVE_OFFICE_MAX_INPUT_BYTES": os.environ.get("CONCLAVE_OFFICE_MAX_INPUT_BYTES", "10000000"),
        "CONCLAVE_OFFICE_WORKER_MEM_MB": str(DEFAULT_WORKER_MEM_MB),
        "CONCLAVE_OFFICE_WORKER_CPU_S": str(DEFAULT_WORKER_CPU_S),
        "CONCLAVE_OFFICE_WORKER_FSIZE_MB": str(DEFAULT_WORKER_FSIZE_MB),
    }
    for k in ("LANG", "LC_ALL", "TMPDIR"):
        if k in os.environ:
            env[k] = os.environ[k]
    return env


def _prov_to_dict(prov: DeliverableProvenance | None) -> dict[str, Any] | None:
    if prov is None:
        return None
    return {
        "space_id": prov.space_id,
        "epoch": prov.epoch,
        "task_id": prov.task_id,
        "root_task_id": prov.root_task_id,
        "sources": list(prov.sources),
        "generated_at": prov.generated_at,
    }
