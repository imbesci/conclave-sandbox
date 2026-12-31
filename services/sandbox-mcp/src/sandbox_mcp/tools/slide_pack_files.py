from __future__ import annotations

from typing import Any

import httpx
from conclave_mcp_kit import ArtifactStore, CoreClient
from conclave_mcp_kit.guard import Call

from sandbox_mcp.tools.office_files import _assert_uri_in_artifact_store


async def _resolve_slide_pack_for_call(
    core: CoreClient | None,
    call: Call,
    *,
    ref: str | None = None,
) -> dict[str, Any] | None:
    resolver = getattr(core, "resolve_task_slide_pack", None)
    if resolver is None:
        return None
    try:
        pack = await resolver(call.claims.task_id, ref=ref)
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return None
        raise ValueError(f"corporate slide pack registry returned HTTP {exc.response.status_code}") from exc
    except httpx.HTTPError as exc:
        raise ValueError("corporate slide pack registry is temporarily unavailable") from exc
    if not pack or not isinstance(pack, dict):
        return None
    pack_labels = [int(x) for x in (pack.get("label_ids") or [])]
    if pack_labels and not (set(pack_labels) <= set(call.permitted)):
        return None
    return pack


async def _fetch_slide_pack_blob_raw(
    artifacts: ArtifactStore | None, uri: str, *, max_bytes: int, kind_label: str
) -> bytes:
    """Pure I/O fetch of a slide-pack blob without mutating shared budget state (safe for asyncio.gather)."""
    safe_uri = _assert_uri_in_artifact_store(artifacts, uri, kind_label)
    try:
        data = await artifacts.get(safe_uri)
    except (FileNotFoundError, OSError) as exc:
        raise ValueError(f"{kind_label} is unavailable in artifact storage") from exc
    if not data:
        raise ValueError(f"{kind_label} is empty")
    if len(data) > max_bytes:
        raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
    return data
