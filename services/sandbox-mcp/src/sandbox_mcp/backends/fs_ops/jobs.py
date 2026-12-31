from __future__ import annotations

import contextlib
import fcntl
import glob
import os
import signal
import subprocess
from typing import Any


def start_job(work: str, job_rel: str, command: str) -> None:
    job = os.path.join(work, job_rel)
    os.makedirs(os.path.dirname(job), exist_ok=True)
    lock = os.open(job + ".lock", os.O_CREAT | os.O_RDWR, 0o600)
    fcntl.flock(lock, fcntl.LOCK_EX)
    log = os.open(job + ".log", os.O_CREAT | os.O_WRONLY | os.O_APPEND, 0o600)
    subprocess.Popen(
        ["sh", "-c", 'sh -c "$1"; echo $? > "$2"', "sh", command, job + ".exit"],
        cwd=work,
        stdin=subprocess.DEVNULL,
        stdout=log,
        stderr=log,
        start_new_session=True,
        pass_fds=[lock],
    )


def list_jobs(work: str, only: str, most: int) -> list[dict[str, Any]]:
    out = []
    prefix = os.path.join(work, ".conclave/jobs/")
    for path in sorted(glob.glob(prefix + (only or "*") + ".lock")):
        job = path[:-5]
        code, log = None, ""
        try:
            with open(job + ".exit") as f:
                code = int(f.read().strip() or -1)
            state = "done"
        except (OSError, ValueError):
            with open(path) as f:
                try:
                    fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
                    state, code = "done", -1
                except OSError:
                    state = "running"
        if only:
            with open(job + ".log", "rb") as f:
                f.seek(max(0, os.path.getsize(job + ".log") - most))
                log = f.read().decode("utf-8", "replace")
        out.append({"state": state, "exit_code": code, "log_tail": log})
    return out


def stop_processes_proc() -> int:
    mine = os.getsid(0)

    def read_stat(pid: int) -> tuple[bytes, int, int]:
        with open(f"/proc/{pid}/stat", "rb") as f:
            rest = f.read().rpartition(b")")[2].split()
        return rest[0], int(rest[1]), int(rest[3])

    keep = {1}
    try:
        with open("/proc/1/comm", "rb") as f:
            init_comm = f.read().strip()
    except OSError:
        init_comm = b""
    if init_comm != b"sleep":
        for pid in sorted(int(n) for n in os.listdir("/proc") if n.isdigit() and n != "1"):
            try:
                _, ppid, _ = read_stat(pid)
                if ppid == 1:
                    with open(f"/proc/{pid}/cmdline", "rb") as cf:
                        if cf.read() == b"sleep\x00infinity\x00":
                            keep.add(pid)
                            break
            except OSError:
                continue
    for name in os.listdir("/proc"):
        if not name.isdigit() or int(name) in keep:
            continue
        try:
            state, _, sid = read_stat(int(name))
        except OSError:
            continue
        if state != b"Z" and sid != mine:
            with contextlib.suppress(OSError):
                os.kill(int(name), signal.SIGKILL)
    left = 0
    for name in os.listdir("/proc"):
        if not name.isdigit() or int(name) in keep:
            continue
        try:
            state, _, sid = read_stat(int(name))
            left += state != b"Z" and sid != mine
        except OSError:
            continue
    return left
