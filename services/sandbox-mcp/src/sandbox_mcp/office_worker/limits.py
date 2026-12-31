from __future__ import annotations

import asyncio
import ctypes
import os
import resource
import sys

DEFAULT_WORKER_TIMEOUT_S = float(os.environ.get("CONCLAVE_OFFICE_WORKER_TIMEOUT_S", "30.0"))


DEFAULT_WORKER_MEM_MB = int(os.environ.get("CONCLAVE_OFFICE_WORKER_MEM_MB", "384"))


DEFAULT_WORKER_CPU_S = int(os.environ.get("CONCLAVE_OFFICE_WORKER_CPU_S", "30"))


DEFAULT_WORKER_FSIZE_MB = int(os.environ.get("CONCLAVE_OFFICE_WORKER_FSIZE_MB", "64"))


MAX_CONCURRENT_WORKERS = max(
    1,
    int(
        os.environ.get(
            "CONCLAVE_OFFICE_MAX_CONCURRENT",
            os.environ.get("CONCLAVE_OFFICE_MAX_CONCURRENT_WORKERS", "2"),
        )
    ),
)


_PREBAKED_MISMATCH_EXIT = 77


_PREBAKED_LATCH_MAX = 512


_OFFICE_MODULES = (
    "pptx_icons.py",
    "pptx_templates.py",
    "pptx_builder.py",
    "pptx_qa.py",
    "pptx_render.py",
    "sandbox_helpers.py",
    "office.py",
    "office_worker.py",
)


_SEMAPHORES: dict[int, asyncio.Semaphore] = {}


def _get_semaphore() -> asyncio.Semaphore:
    """Return a per-event-loop semaphore bounding concurrent Office worker invocations (N9)."""
    loop_id = id(asyncio.get_running_loop())
    sem = _SEMAPHORES.get(loop_id)
    if sem is None:
        sem = asyncio.Semaphore(MAX_CONCURRENT_WORKERS)
        _SEMAPHORES[loop_id] = sem
    return sem


class OfficeWorkerError(RuntimeError):
    """Failure of the isolated Office worker, on one line (never a raw Rust trace)."""


def disable_process_dumpable() -> None:
    """Set Linux `PR_SET_DUMPABLE=0` so child processes cannot read `/proc/<ppid>/environ` or ptrace (N9)."""
    if not sys.platform.startswith("linux"):
        return
    try:
        libc = ctypes.CDLL("libc.so.6")
        pr_set_dumpable = 4
        libc.prctl(pr_set_dumpable, 0, 0, 0, 0)
    except OSError:
        pass


def _apply_resource_limits() -> None:
    disable_process_dumpable()
    cpu_s = max(5, DEFAULT_WORKER_CPU_S)
    fsize = max(16, DEFAULT_WORKER_FSIZE_MB) * 1024 * 1024
    for rlimit_name, val in ((resource.RLIMIT_CPU, cpu_s), (resource.RLIMIT_FSIZE, fsize)):
        try:
            _soft, hard = resource.getrlimit(rlimit_name)
            cap = val if hard in (-1, resource.RLIM_INFINITY) else min(val, hard)
            resource.setrlimit(rlimit_name, (cap, hard))
        except (ValueError, OSError):
            pass
    if sys.platform.startswith("linux") and hasattr(resource, "RLIMIT_AS"):
        mem_bytes = max(128, DEFAULT_WORKER_MEM_MB) * 1024 * 1024
        try:
            _, hard = resource.getrlimit(resource.RLIMIT_AS)
            cap = mem_bytes if hard in (-1, resource.RLIM_INFINITY) else min(mem_bytes, hard)
            resource.setrlimit(resource.RLIMIT_AS, (cap, hard))
        except (ValueError, OSError):
            pass
