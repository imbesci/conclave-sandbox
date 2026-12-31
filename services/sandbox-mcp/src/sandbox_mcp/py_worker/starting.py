from __future__ import annotations

import os
import signal
import sys

from sandbox_mcp.py_worker.processes import _hide_memory
from sandbox_mcp.py_worker.supervisor import Supervisor


def supervisor_main(cfg: dict) -> None:
    """Start in the background and return once the socket is there, so the command that started us can finish."""
    r, w = os.pipe()
    if os.fork():
        os.close(w)
        ok = os.read(r, 2) == b"ok"
        sys.stdout.write("ready" if ok else "failed")
        sys.stdout.flush()
        os._exit(0 if ok else 1)
    os.setsid()
    if os.fork():
        os._exit(0)
    _hide_memory()
    os.close(r)
    null = os.open(os.devnull, os.O_RDWR)
    for fd in (0, 1, 2):
        os.dup2(null, fd)
    os.closerange(3, w)
    os.closerange(w + 1, 4096)
    signal.signal(signal.SIGPIPE, signal.SIG_IGN)
    signal.signal(signal.SIGHUP, signal.SIG_IGN)
    signal.signal(signal.SIGINT, signal.SIG_IGN)
    s = Supervisor(cfg)
    s.listen()
    s.start_runner()
    os.write(w, b"ok")
    os.close(w)
    s.forever()
