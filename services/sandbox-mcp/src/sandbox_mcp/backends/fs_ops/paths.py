from __future__ import annotations

import os
import posixpath

UNREADABLE_NAME = "its name isn't readable text; rename it to have it saved"


STREAM_CHUNK = 1024 * 1024


class FsPathError(ValueError):
    """Raised when a path escapes the sandbox work folder or traverses a symlink."""


def readable_name(name: str) -> str | None:
    """How to show a file name that isn't valid text (from an old zip, say), or None when fine."""
    shown = os.fsencode(name).decode("utf-8", "replace")
    return None if shown == name else shown


def safe_rel(path: str) -> str:
    if not path or path.startswith("/") or "\x00" in path:
        raise FsPathError("use a path relative to the work folder")
    norm = posixpath.normpath(path)
    if norm == ".." or norm.startswith("../"):
        raise FsPathError("paths must stay inside the work folder")
    return norm


def open_rel_safe(work: str, rel_path: str, *, allow_conclave: bool = False) -> tuple[int, int, str]:
    """Walk ``rel_path`` under ``work`` with ``O_DIRECTORY | O_NOFOLLOW`` and open leaf with ``O_NOFOLLOW | O_NONBLOCK``."""
    rel = safe_rel(rel_path)
    parts = [p for p in rel.split("/") if p and p != "."]
    if not parts or (not allow_conclave and parts[0] == ".conclave"):
        raise FsPathError("paths must stay inside the work folder")
    cur = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
    try:
        for part in parts[:-1]:
            nxt = os.open(part, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
            os.close(cur)
            cur = nxt
        leaf = parts[-1]
        fd = os.open(leaf, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cur)
        return fd, cur, leaf
    except Exception:
        os.close(cur)
        raise
