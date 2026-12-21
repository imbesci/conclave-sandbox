"""Local development backend: a folder per sandbox and a subprocess per command.

This is not a security boundary. It drops the network with a user namespace when ``unshare`` allows it, caps
CPU time, memory and file size, and starts from an empty environment, which is enough to run the stack and the
tests on a laptop. Use the Docker or Kubernetes backend for anything shared.
"""

from __future__ import annotations

import asyncio
import os
import resource
import shutil
import signal
import sys
from pathlib import Path

from .base import Backend, ExecResult


def _set_clamped(limit_id: int, value: int) -> None:
    try:
        _, hard = resource.getrlimit(limit_id)
        if hard != resource.RLIM_INFINITY and value > hard:
            value = hard
        resource.setrlimit(limit_id, (value, value if hard == resource.RLIM_INFINITY else hard))
    except (ValueError, OSError):
        pass


def _limits(cpu_seconds: int) -> None:
    _set_clamped(resource.RLIMIT_CPU, cpu_seconds)
    # On macOS arm64, dyld's shared cache maps >2 GiB virtual memory; RLIMIT_AS causes immediate exec failures.
    if sys.platform != "darwin":
        mem = int(os.environ.get("CONCLAVE_SANDBOX_LOCAL_MEMORY", str(2 * 1024**3)))
        _set_clamped(resource.RLIMIT_AS, mem)
    _set_clamped(resource.RLIMIT_FSIZE, 512 * 1024**2)


class LocalBackend(Backend):
    name = "local"

    def __init__(self, root: str | None = None) -> None:
        self.root = Path(root or os.environ.get("CONCLAVE_SANDBOX_ROOT", "/tmp/conclave-sandboxes"))
        self.isolate_net = os.environ.get("CONCLAVE_SANDBOX_LOCAL_NET", "none") == "none" and shutil.which("unshare") is not None

    async def create(self, sandbox_id: str, template: str) -> dict:
        work = self.root / sandbox_id / "work"
        work.mkdir(parents=True, exist_ok=True)
        return {"work": str(work)}

    async def run(self, handle: dict, script: str, timeout: int, stdin: str | None = None) -> ExecResult:
        work = handle["work"]
        argv = ["sh", "-c", script]
        if self.isolate_net:
            argv = ["unshare", "-rn", *argv]
        py_bin = os.path.dirname(sys.executable)
        env = {
            "PATH": f"{py_bin}:/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin",
            "HOME": work,
            "LANG": "C.UTF-8",
            "PYTHONDONTWRITEBYTECODE": "1",
            "MPLBACKEND": "Agg",
        }
        proc = await asyncio.create_subprocess_exec(
            *argv,
            cwd=work,
            env=env,
            stdin=asyncio.subprocess.PIPE if stdin is not None else asyncio.subprocess.DEVNULL,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
            start_new_session=True,
            preexec_fn=lambda: _limits(timeout + 5),
        )
        try:
            out, err = await asyncio.wait_for(proc.communicate(stdin.encode() if stdin is not None else None), timeout)
        except TimeoutError:
            try:
                os.killpg(proc.pid, signal.SIGKILL)
            except ProcessLookupError:
                pass
            out, err = await proc.communicate()
            return ExecResult(-9, out.decode(errors="replace"), err.decode(errors="replace"), timed_out=True)
        return ExecResult(proc.returncode or 0, out.decode(errors="replace"), err.decode(errors="replace"))

    async def destroy(self, handle: dict) -> None:
        work = Path(handle["work"])
        await asyncio.to_thread(shutil.rmtree, work.parent, True)
