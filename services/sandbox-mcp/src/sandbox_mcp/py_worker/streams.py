from __future__ import annotations

import os
import sys

from sandbox_mcp.py_worker.processes import _children


def _memory_mb(pid: int, extra_pids: list[int] = ()) -> float:
    all_pids = list(dict.fromkeys([pid, *_children(pid), *extra_pids]))
    if sys.platform.startswith("linux"):
        pages = 0
        for p in all_pids:
            try:
                with open(f"/proc/{p}/statm") as f:
                    fields = f.read().split()
                pages += int(fields[1]) - int(fields[2])
            except (OSError, ValueError, IndexError):
                continue
        return pages * os.sysconf("SC_PAGE_SIZE") / 1e6
    if sys.platform == "darwin":
        import ctypes

        libc = ctypes.CDLL(None)
        total = 0
        buf = (ctypes.c_uint64 * 64)()
        for p in all_pids:
            try:
                if libc.proc_pid_rusage(p, 0, ctypes.byref(buf)) == 0:
                    total += buf[9]
            except (OSError, AttributeError):
                continue
        return total / 1e6
    return 0.0


class _Stream:
    """One output stream of one cell: keeps the beginning and the end, counts the rest."""

    def __init__(self, fd: int, limit: int) -> None:
        self.fd, self.half = fd, limit // 2
        self.head, self.tail, self.dropped, self.open = b"", b"", 0, True

    def read(self, budget: int = 64) -> bool:
        """Take what is waiting. False once the stream has ended."""
        for _ in range(budget):
            try:
                part = os.read(self.fd, 65536)
            except BlockingIOError:
                return True
            except OSError:
                part = b""
            if not part:
                self.open = False
                return False
            room = self.half - len(self.head)
            if room > 0:
                self.head += part[:room]
                part = part[room:]
            if part:
                both = self.tail + part
                self.tail = both[-self.half :]
                self.dropped += len(both) - len(self.tail)
        return True

    def text(self) -> str:
        middle = f"\n...[{self.dropped} bytes left out]...\n".encode() if self.dropped else b""
        return (self.head + middle + self.tail).decode("utf-8", "replace")

    def forget(self) -> None:
        self.head, self.tail, self.dropped, self.half = b"", b"", 0, 0
