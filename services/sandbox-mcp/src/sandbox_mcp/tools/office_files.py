from __future__ import annotations

import stat
from pathlib import Path
from urllib.parse import urlparse

from conclave_mcp_kit import ArtifactStore, CoreClient
from conclave_mcp_kit.guard import Call

from sandbox_mcp.backends import Backend, safe_user_path
from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.tools.results import loadable


async def _load_office_input(
    core: CoreClient | None,
    backend: Backend | None,
    artifacts: ArtifactStore | None,
    sessions,
    call: Call,
    held: SessionLease,
    path: str | None,
    artifact_id: str | None,
    *,
    taint_now: bool = True,
) -> tuple[bytes, str, list[int], dict | None]:
    """Read Office file bytes either from `/work/<path>` or from a permitted space `artifact_id`
    with strict input size bounds on BOTH branches (H1)."""
    if bool(path) == bool(artifact_id):
        raise ValueError("provide exactly one of path or artifact_id")
    if artifact_id:
        art = await loadable(core, call, artifact_id)
        if not art:
            raise FileNotFoundError("that artifact isn't available here")
        declared_size = art.get("size_bytes")
        if isinstance(declared_size, int) and declared_size > MAX_OFFICE_INPUT_BYTES:
            raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
        data = await artifacts.get(art["uri"])
        if len(data) > MAX_OFFICE_INPUT_BYTES:
            raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
        if taint_now:
            labels = await sessions.taint(call, held, art["label_ids"])
            await sessions.record_input(
                held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"])
            )
        else:
            labels = list(held.session["label_ids"])
        return data, str(art["name"]), labels, art
    src = safe_user_path(path or "")
    data = await backend.get_file(held.handle, src, max_bytes=MAX_OFFICE_INPUT_BYTES)
    if len(data) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
    labels = list(held.session["label_ids"])
    return data, src, labels, None


def _stat_local_sandbox_file(backend: Backend | None, held: SessionLease, rel_path: str) -> int | None:
    """Best-effort in-process lstat size for LocalBackend paths (never follows symlinks)."""
    if getattr(backend, "name", "") != "local":
        return None
    work = held.handle.get("work") if isinstance(held.handle, dict) else None
    if not work:
        return None
    try:
        root = Path(str(work)).resolve()
        cand = root / rel_path
        if cand.is_symlink():
            return None
        st = cand.lstat()
        if not stat.S_ISREG(st.st_mode):
            return None
        if not cand.resolve().is_relative_to(root):
            return None
        return int(st.st_size)
    except OSError:
        return None


def _assert_uri_in_artifact_store(artifacts: ArtifactStore | None, uri: str, kind_label: str) -> str:
    """Defense-in-depth containment check: slide pack URIs must reside inside `artifacts.base`."""
    u = str(uri or "").strip()
    parsed = urlparse(u)
    base = urlparse(artifacts.base.rstrip("/"))
    if parsed.scheme == base.scheme == "file" and not parsed.netloc:
        resolved = Path(parsed.path).resolve()
        base_resolved = Path(base.path).resolve()
        if resolved.is_relative_to(base_resolved) and resolved != base_resolved:
            return u
    elif parsed.scheme == base.scheme == "s3" and parsed.netloc == base.netloc:
        base_prefix = base.path.rstrip("/")
        if parsed.path.startswith(f"{base_prefix}/") and ".." not in parsed.path.split("/"):
            return u
    raise ValueError(f"{kind_label} URI is outside Conclave artifact storage")


def _stat_local_uri_file(uri: str) -> int | None:
    parsed = urlparse(uri)
    if parsed.scheme != "file" or parsed.netloc:
        return None
    try:
        st = Path(parsed.path).stat()
        return int(st.st_size) if stat.S_ISREG(st.st_mode) else None
    except OSError:
        return None
