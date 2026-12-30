from __future__ import annotations

import os

from .base import Backend, ExecHandshakeError, ExecResult, SandboxPathError, safe_path, safe_user_path


def backend_from_env() -> Backend:
    kind = os.environ.get("CONCLAVE_SANDBOX_BACKEND", "local")
    if kind == "kubernetes":
        from .kubernetes import KubernetesBackend

        return KubernetesBackend()
    if kind == "docker":
        from .docker import DockerBackend

        return DockerBackend()
    from .local import LocalBackend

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
