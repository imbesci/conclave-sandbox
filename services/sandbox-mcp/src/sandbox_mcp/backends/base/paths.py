from __future__ import annotations

import posixpath


class SandboxPathError(ValueError):
    pass


class ExecHandshakeError(RuntimeError):
    """Exec failed before the remote command started (e.g., pod exec WebSocket handshake rejected)."""


def safe_path(path: str) -> str:
    """A path inside /work. Absolute paths and ``..`` are refused before anything reaches the sandbox."""
    if not path or path.startswith("/") or "\x00" in path:
        raise SandboxPathError("use a path relative to the work folder")
    norm = posixpath.normpath(path)
    if norm == ".." or norm.startswith("../"):
        raise SandboxPathError("paths must stay inside the work folder")
    return norm


def safe_user_path(path: str) -> str:
    """A user-accessible path inside /work: refuses ``.conclave`` and its reserved internal files."""
    norm = safe_path(path)
    if norm == ".conclave" or norm.startswith(".conclave/"):
        raise SandboxPathError("paths inside .conclave are reserved")
    return norm
