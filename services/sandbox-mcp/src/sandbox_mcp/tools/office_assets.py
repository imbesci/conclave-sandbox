from __future__ import annotations

from conclave_mcp_kit import ArtifactStore, CoreClient
from conclave_mcp_kit.guard import Call

from sandbox_mcp.backends import Backend, safe_user_path
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.tools.results import loadable


class _AssetLoadError(Exception):
    """Raised when loading/validating auxiliary PPTX assets fails after reading one or more labeled artifacts (M1)."""

    def __init__(self, message: str, labels: list[int], art_inputs: list[tuple[str, dict]]) -> None:
        super().__init__(message)
        self.labels = sorted(set(labels))
        self.art_inputs = list(art_inputs)


async def _fetch_optional_asset_raw(
    core: CoreClient | None,
    backend: Backend | None,
    artifacts: ArtifactStore | None,
    call: Call,
    held: SessionLease,
    *,
    path: str | None = None,
    artifact_id: str | None = None,
    max_bytes: int = 5_000_000,
    kind_label: str = "asset",
    preloaded_art: dict | None = None,
) -> tuple[bytes, str, list[int], dict | None]:
    """Pure I/O fetch of an auxiliary asset without mutating shared budget state (safe for asyncio.gather)."""
    if bool(path) == bool(artifact_id):
        raise ValueError(f"{kind_label} requires exactly one of path or artifact_id")
    if path is not None and not isinstance(path, str):
        raise ValueError(f"{kind_label} path must be a string")
    if artifact_id is not None and not isinstance(artifact_id, str):
        raise ValueError(f"{kind_label} artifact_id must be a string")
    if artifact_id:
        art = preloaded_art if preloaded_art is not None else await loadable(core, call, artifact_id)
        if not art:
            raise FileNotFoundError(f"{kind_label} artifact isn't available here")
        declared_size = art.get("size_bytes")
        if isinstance(declared_size, int) and declared_size > max_bytes:
            raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
        data = await artifacts.get(art["uri"])
        if len(data) > max_bytes:
            raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
        return data, str(art["name"]), list(art["label_ids"]), art
    src = safe_user_path(path or "")
    data = await backend.get_file(held.handle, src, max_bytes=max_bytes)
    if len(data) > max_bytes:
        raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
    return data, src, [], None
