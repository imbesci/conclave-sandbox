from __future__ import annotations

import hashlib
import os
import stat
import time
from collections.abc import Callable
from typing import Any

from sandbox_mcp.backends.fs_ops.marks import check_mark
from sandbox_mcp.backends.fs_ops.paths import (
    STREAM_CHUNK,
    UNREADABLE_NAME,
    FsPathError,
    open_rel_safe,
    readable_name,
)


def _proc_open_for_write() -> set[tuple[int, int]]:
    open_write: set[tuple[int, int]] = set()
    if not os.path.isdir("/proc"):
        return open_write
    me = os.getpid()
    for name in os.listdir("/proc"):
        if not name.isdigit() or int(name) == me:
            continue
        fd_dir, info_dir = f"/proc/{name}/fd", f"/proc/{name}/fdinfo"
        try:
            fds = os.listdir(fd_dir)
        except OSError:
            continue
        for fd in fds:
            try:
                flags = 0
                with open(f"{info_dir}/{fd}", errors="ignore") as f:
                    for line in f:
                        if line.startswith("flags:"):
                            flags = int(line.split()[1], 8)
                            break
                if (flags & 3) != 0:
                    st = os.stat(f"{fd_dir}/{fd}")
                    if stat.S_ISREG(st.st_mode):
                        open_write.add((st.st_dev, st.st_ino))
            except (OSError, ValueError):
                continue
    return open_write


def hash_file(work: str, rel_path: str, exp_sz: int, exp_mt: int, limit: int) -> dict[str, Any] | None:
    """Compute SHA-256 of one regular file under ``work`` verifying size, mtime, and inode (None if changed)."""
    try:
        fd, parent_fd, leaf = open_rel_safe(work, rel_path)
    except (OSError, FsPathError):
        return None
    try:
        st1 = os.fstat(fd)
        if (
            not stat.S_ISREG(st1.st_mode)
            or st1.st_size != exp_sz
            or st1.st_mtime_ns != exp_mt
            or st1.st_size > limit
        ):
            return None
        h = hashlib.sha256()
        total = 0
        while chunk := os.read(fd, STREAM_CHUNK):
            total += len(chunk)
            if total > limit:
                return None
            h.update(chunk)
        st2 = os.fstat(fd)
        stl = os.lstat(leaf, dir_fd=parent_fd)
        if (
            total != exp_sz
            or st2.st_size != exp_sz
            or st2.st_mtime_ns != exp_mt
            or st2.st_ino != st1.st_ino
            or stl.st_ino != st1.st_ino
        ):
            return None
        return {"sha256": h.hexdigest(), "bytes": exp_sz, "mtime_ns": exp_mt, "mode": st1.st_mode & 0o777}
    except OSError:
        return None
    finally:
        os.close(fd)
        os.close(parent_fd)


def walk(hard_cap, over_limit, seen, dfd: int, prefix: str) -> None:
    if len(seen) >= hard_cap:
        return
    try:
        with os.scandir(dfd) as it:
            entries = sorted(it, key=lambda e: e.name)
    except OSError:
        return
    for e in entries:
        if len(seen) >= hard_cap:
            break
        name = e.name
        if (not prefix and name == ".conclave") or name == "__pycache__":
            continue
        shown = readable_name(name)
        if shown is not None:
            over_limit.append([f"{prefix}/{shown}" if prefix else shown, UNREADABLE_NAME])
            continue
        try:
            st = os.lstat(name, dir_fd=dfd)
        except OSError:
            continue
        rel = f"{prefix}/{name}" if prefix else name
        if stat.S_ISDIR(st.st_mode):
            try:
                sub = os.open(name, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=dfd)
            except OSError:
                continue
            try:
                walk(hard_cap, over_limit, seen, sub, rel)
            finally:
                os.close(sub)
        elif stat.S_ISREG(st.st_mode):
            seen.append((rel, st.st_size, st.st_mtime_ns, st.st_mode & 0o777, st.st_dev, st.st_ino))


def _walk_work_folder(work: str, max_files: int):
    now_ns = time.time_ns()
    hard_cap = max(max_files * 4, 20_000)
    seen: list[tuple[str, int, int, int, int, int]] = []
    over_limit: list[list[str]] = []

    root_fd = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
    try:
        walk(hard_cap, over_limit, seen, root_fd, "")
    finally:
        os.close(root_fd)

    if len(seen) > max_files:
        seen.sort(key=lambda x: (x[1], x[0]))
        for rel, *_ in seen[max_files:]:
            over_limit.append([rel, "exceeds file count limit"])
        seen = seen[:max_files]
    seen.sort(key=lambda x: x[0])
    return now_ns, seen, over_limit


def scan_work(
    work: str,
    known_compact: dict[str, list[int]],
    *,
    max_files: int,
    max_file_bytes: int,
    interim: bool,
    check_open: bool,
    own_paths: set[str],
    settle_ns: int,
    expected_mark: str,
    control_dir: str,
    ended: bool = False,
    open_writer_fn: Callable[[], tuple[set[int], set[tuple[int, int]]]] | None = None,
    do_hash: bool = False,
) -> dict[str, Any]:
    """Compare ``work`` against ``known_compact`` without following symlinks."""
    lost = {
        "unchanged": [],
        "changed": [],
        "deleted": [],
        "unstable": [],
        "over_limit": [],
        "workspace_lost": True,
    }
    if ended or check_mark(work, control_dir, expected_mark) != "ok":
        return lost

    now_ns, seen, over_limit = _walk_work_folder(work, max_files)

    unchanged: list[str] = []
    candidates: list[tuple[str, int, int, int, int, int]] = []
    unstable: list[str] = []
    seen_paths: set[str] = set()

    inos: set[int] = set()
    dev_inos: set[tuple[int, int]] = (
        _proc_open_for_write() if (check_open and open_writer_fn is None) else set()
    )

    for item in seen:
        rel, size, mtime_ns, mode, dev, ino = item
        seen_paths.add(rel)
        if check_open and open_writer_fn is None and (dev, ino) in dev_inos:
            unstable.append(rel)
            continue
        prev = known_compact.get(rel)
        if prev is not None and prev[0] == size and prev[1] == mtime_ns:
            unchanged.append(rel)
        else:
            candidates.append(item)

    if check_open and open_writer_fn is not None and candidates:
        inos, dev_inos = open_writer_fn()

    changed: list[dict[str, Any]] = []
    for rel, size, mtime_ns, mode, dev, ino in candidates:
        if check_open and (ino in inos or (dev, ino) in dev_inos):
            unstable.append(rel)
            continue
        if (interim or (check_open and rel not in own_paths)) and (now_ns - mtime_ns) < settle_ns:
            unstable.append(rel)
            continue
        if size > max_file_bytes:
            over_limit.append([rel, f"exceeds {max_file_bytes // 1_000_000} MB file size limit"])
            continue
        if do_hash:
            hashed = hash_file(work, rel, size, mtime_ns, max_file_bytes)
            if hashed is None:
                unstable.append(rel)
                continue
            changed.append({"path": rel, **hashed})
        else:
            changed.append({"path": rel, "bytes": size, "mtime_ns": mtime_ns, "mode": mode, "sha256": None})

    if check_mark(work, control_dir, expected_mark) != "ok":
        return lost
    deleted = sorted(p for p in known_compact if p not in seen_paths)
    return {
        "unchanged": unchanged,
        "changed": changed,
        "deleted": deleted,
        "unstable": unstable,
        "over_limit": over_limit,
        "workspace_lost": False,
    }


def read_part_checked(work: str, rel: str, off: int, sz: int, exp_sz: int, exp_mt: int) -> bytes | None:
    try:
        fd, parent_fd, leaf = open_rel_safe(work, rel)
    except (OSError, FsPathError):
        return None
    try:
        st1 = os.fstat(fd)
        if not stat.S_ISREG(st1.st_mode) or st1.st_size != exp_sz or st1.st_mtime_ns != exp_mt:
            return None
        os.lseek(fd, off, 0)
        chunk = os.read(fd, sz)
        st2 = os.fstat(fd)
        stl = os.lstat(leaf, dir_fd=parent_fd)
        if st2.st_size != exp_sz or st2.st_mtime_ns != exp_mt or stl.st_ino != st1.st_ino:
            return None
        return chunk
    except OSError:
        return None
    finally:
        os.close(fd)
        os.close(parent_fd)
