from __future__ import annotations

import asyncio
import contextlib
import os
import resource
import signal
import subprocess
import sys
from pathlib import Path


def _set_clamped(limit_id: int, value: int) -> None:
    try:
        _, hard = resource.getrlimit(limit_id)
        if hard != resource.RLIM_INFINITY and value > hard:
            value = hard
        resource.setrlimit(limit_id, (value, value if hard == resource.RLIM_INFINITY else hard))
    except (ValueError, OSError):
        pass


def _address_space() -> int:
    return int(os.environ.get("CONCLAVE_SANDBOX_LOCAL_MEMORY", str(2 * 1024**3)))


FILE_BYTES = 512 * 1024**2


def _limits(cpu_seconds: int) -> None:
    _set_clamped(resource.RLIMIT_CPU, cpu_seconds)
    if sys.platform != "darwin":
        _set_clamped(resource.RLIMIT_AS, _address_space())
    _set_clamped(resource.RLIMIT_FSIZE, FILE_BYTES)


class ProcessControl:
    async def stop_processes(self, handle: dict) -> None:
        await asyncio.to_thread(self._stop_processes, handle)

    def _stop_processes(self, handle: dict) -> None:
        self._stop_supervisor(handle)
        for _ in range(5):
            left = [p for p in self._inside(handle["work"]) if p != os.getpid()]
            if not left:
                return
            for pid in left:
                with contextlib.suppress(OSError):
                    os.kill(pid, signal.SIGKILL)

    def _stop_supervisor(self, handle: dict) -> None:
        """The control folder is out of session code's reach, so the process number in it is the supervisor's own."""
        control = self.control_dir(handle)
        try:
            pid = int(Path(control, "pid").read_text())
            told = subprocess.run(
                ["/bin/ps", "-ww", "-o", "command=", "-p", str(pid)],
                capture_output=True,
                text=True,
                timeout=10,
                check=False,
            ).stdout
        except (OSError, ValueError, subprocess.SubprocessError):
            return
        if control in told:
            with contextlib.suppress(OSError):
                os.kill(pid, signal.SIGKILL)
        with contextlib.suppress(OSError):
            os.unlink(Path(control, "pid"))
