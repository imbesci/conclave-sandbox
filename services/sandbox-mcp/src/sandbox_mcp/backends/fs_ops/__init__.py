"""Single-source-of-truth sandbox filesystem operations (with ``O_NOFOLLOW`` dir_fd walks for workspace scan/mark/restore).

Used directly in-process by ``LocalBackend`` and shipped via stdin over ``python -I`` by remote
``Backend`` implementations (Docker / Kubernetes), eliminating code drift and duplication.
Must import ONLY Python standard library modules so it runs inside isolated ``python -I`` sandboxes.
"""
