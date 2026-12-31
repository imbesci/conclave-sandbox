from __future__ import annotations

import contextlib
import os
import shutil
import stat
import sys


def _hide_memory() -> None:
    """No other process of this user may attach to this one or read its memory, where the key is."""
    try:
        import ctypes

        libc = ctypes.CDLL(None)
        if sys.platform.startswith("linux"):
            libc.prctl(4, 0, 0, 0, 0)
            libc.prctl(36, 1, 0, 0, 0)
        elif sys.platform == "darwin":
            libc.ptrace(31, 0, None, 0)
    except (OSError, AttributeError):
        pass


def _children(pid: int) -> list[int]:
    """Every descendant process below ``pid``, on both Linux and macOS."""
    if sys.platform.startswith("linux"):
        parents: dict[int, list[int]] = {}
        for name in os.listdir("/proc"):
            if name.isdigit():
                try:
                    with open(f"/proc/{name}/stat", "rb") as f:
                        parents.setdefault(int(f.read().rpartition(b")")[2].split()[1]), []).append(int(name))
                except (OSError, ValueError, IndexError):
                    continue
        out, todo = [], [pid]
        seen = {pid}
        while todo:
            for p in parents.get(todo.pop(), []):
                if p not in seen:
                    seen.add(p)
                    out.append(p)
                    todo.append(p)
        return out
    if sys.platform == "darwin":
        import ctypes

        libc = ctypes.CDLL(None, use_errno=True)
        libc.proc_listchildpids.argtypes = [ctypes.c_int, ctypes.c_void_p, ctypes.c_int]
        libc.proc_listchildpids.restype = ctypes.c_int
        out, todo, seen = [], [pid], {pid}
        while todo:
            cur = todo.pop()
            n = libc.proc_listchildpids(cur, None, 0)
            if n <= 0:
                continue
            buf = (ctypes.c_int * (n + 16))()
            got = libc.proc_listchildpids(cur, buf, ctypes.sizeof(buf))
            for p in buf[:got]:
                if p > 0 and p not in seen:
                    seen.add(p)
                    out.append(p)
                    todo.append(p)
        return out
    return []


def _runner_seatbelt_pids(mark: str, root: str) -> list[int]:
    """On macOS, find every process confined to THIS runner's seatbelt (even double-forked orphans)."""
    if sys.platform != "darwin" or not mark or not root:
        return []
    import ctypes

    libc = ctypes.CDLL(None, use_errno=True)
    libc.sandbox_check.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int]
    no_report = 0x40000000
    path_filter = 1
    root_b, mark_b = root.encode(), mark.encode()
    count = libc.proc_listallpids(None, 0)
    if count <= 0:
        return []
    pids = (ctypes.c_int * (count + 200))()
    count = libc.proc_listallpids(pids, ctypes.sizeof(pids))
    return [
        p
        for p in pids[:count]
        if p > 1
        and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, root_b) == 1
        and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, mark_b) == 0
        and libc.sandbox_check(p, b"file-read-xattr", path_filter | no_report, mark_b) == 1
    ]


def _sandbox_pids(work: str, root: str) -> list[int]:
    """Every process confined to ``work`` under ``root`` (including detached background jobs)."""
    me = os.getpid()
    if sys.platform == "darwin" and work and root:
        import ctypes

        libc = ctypes.CDLL(None, use_errno=True)
        libc.sandbox_check.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int]
        no_report, path_filter = 0x40000000, 1
        root_b, work_b = root.encode(), work.encode()
        count = libc.proc_listallpids(None, 0)
        if count <= 0:
            return []
        pids = (ctypes.c_int * (count + 200))()
        count = libc.proc_listallpids(pids, ctypes.sizeof(pids))
        return [
            p
            for p in pids[:count]
            if p > 1
            and p != me
            and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, root_b) == 1
            and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, work_b) == 0
        ]
    if sys.platform.startswith("linux") and work and os.path.isdir("/proc"):
        mark = b"HOME=" + work.encode() + b"\0"
        out: list[int] = []
        for name in os.listdir("/proc"):
            if name.isdigit() and int(name) != me:
                with contextlib.suppress(OSError), open(f"/proc/{name}/environ", "rb") as f:
                    if mark in f.read() + b"\0":
                        out.append(int(name))
        return out
    return []


def _container_other_pids() -> list[int]:
    """On Linux containers, every non-zombie user process except PID 1, Docker's keepalive sleep, and ourselves."""
    if not (sys.platform.startswith("linux") and os.path.isdir("/proc")):
        return []
    me = os.getpid()
    keep = {1, me}
    try:
        with open("/proc/1/comm", "rb") as f:
            init_comm = f.read().strip()
    except OSError:
        init_comm = b""

    def read_stat(pid: int) -> tuple[bytes, int]:
        with open(f"/proc/{pid}/stat", "rb") as f:
            rest = f.read().rpartition(b")")[2].split()
        return rest[0], int(rest[1])

    if init_comm != b"sleep":
        for name in sorted(os.listdir("/proc")):
            if not name.isdigit() or name == "1":
                continue
            pid = int(name)
            try:
                _, ppid = read_stat(pid)
                if ppid == 1:
                    with open(f"/proc/{pid}/cmdline", "rb") as f:
                        if f.read() == b"sleep\x00infinity\x00":
                            keep.add(pid)
                            break
            except (OSError, ValueError, IndexError):
                continue

    out: list[int] = []
    for name in os.listdir("/proc"):
        if not name.isdigit():
            continue
        pid = int(name)
        if pid in keep:
            continue
        try:
            state, _ = read_stat(pid)
        except (OSError, ValueError, IndexError):
            continue
        if state != b"Z":
            out.append(pid)
    return out


def _unlock_tree_safe(root: str) -> None:
    """Restore owner rwx on directories under ``root`` without following symlinks."""
    flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW

    def _walk(dir_fd: int) -> None:
        with contextlib.suppress(OSError):
            os.fchmod(dir_fd, 0o700)
        try:
            names = os.listdir(dir_fd)
        except OSError:
            return
        for name in names:
            try:
                st = os.lstat(name, dir_fd=dir_fd)
            except OSError:
                continue
            if stat.S_ISDIR(st.st_mode):
                with contextlib.suppress(OSError):
                    os.chmod(name, 0o700, dir_fd=dir_fd)
                try:
                    sub_fd = os.open(name, flags, dir_fd=dir_fd)
                except OSError:
                    continue
                try:
                    _walk(sub_fd)
                finally:
                    os.close(sub_fd)

    try:
        top_fd = os.open(root, flags)
    except OSError:
        return
    try:
        _walk(top_fd)
    finally:
        os.close(top_fd)


def _clear_dir_contents(path: str) -> None:
    """Remove every entry inside ``path`` (keeping ``path`` itself) without following symlinks."""
    _unlock_tree_safe(path)
    try:
        entries = list(os.scandir(path))
    except OSError:
        return
    for entry in entries:
        with contextlib.suppress(OSError):
            if entry.is_dir(follow_symlinks=False):
                shutil.rmtree(entry.path, ignore_errors=True)
            else:
                os.unlink(entry.path)
