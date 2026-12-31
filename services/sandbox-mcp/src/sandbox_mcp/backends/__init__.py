from __future__ import annotations

import os

from sandbox_mcp.backends.base.backend import Backend
from sandbox_mcp.backends.base.paths import ExecHandshakeError, SandboxPathError, safe_path, safe_user_path
from sandbox_mcp.backends.base.results import ExecResult


def backend_from_env() -> Backend:
    kind = os.environ.get("CONCLAVE_SANDBOX_BACKEND", "local")
    if kind == "kubernetes":
        from sandbox_mcp.backends.kubernetes import KubernetesBackend

        return KubernetesBackend()
    if kind == "docker":
        from sandbox_mcp.backends.docker import DockerBackend

        return DockerBackend()
    from sandbox_mcp.backends.local.backend import LocalBackend

    return LocalBackend()


__all__ = [
    "Backend",
    "ExecHandshakeError",
    "ExecResult",
    "SandboxPathError",
    "backend_from_env",
    "safe_path",
    "safe_user_path",
]
