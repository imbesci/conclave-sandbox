from __future__ import annotations

import asyncio
import contextlib
import ctypes
import logging
import os
import shlex
import shutil
import signal
import subprocess
import sys
from pathlib import Path

from sandbox_mcp.backends.base.backend import Backend
from sandbox_mcp.backends.base.limits import TOO_MUCH
from sandbox_mcp.backends.base.paths import ExecHandshakeError
from sandbox_mcp.backends.base.results import ExecResult, collect
from sandbox_mcp.backends.fs_ops import marks
from sandbox_mcp.backends.local.processes import FILE_BYTES, ProcessControl, _address_space, _limits
from sandbox_mcp.backends.local.seatbelt import HIDE_OTHERS, SANDBOX_EXEC, SEATBELT, Confinement
from sandbox_mcp.backends.local.work_files import WorkFiles

log = logging.getLogger("conclave.sandbox.local")


class LocalBackend(Confinement, ProcessControl, WorkFiles, Backend):
    name = "local"
    memory_mb = int(os.environ.get("CONCLAVE_SANDBOX_PYTHON_MEMORY_MB", "2000"))

    def __init__(self, root: str | None = None) -> None:
        self.root = Path(root or os.environ.get("CONCLAVE_SANDBOX_ROOT", "/tmp/conclave-sandboxes"))
        self.isolate_net = os.environ.get("CONCLAVE_SANDBOX_LOCAL_NET", "none") == "none"
        self._warming: asyncio.subprocess.Process | None = None

    def _works(self, kind: str) -> bool:
        """Try it for real: own files stay, a neighbour's are out of sight, Python runs."""
        probe = self.root / f".probe-{os.getpid()}"
        mine, other = probe / "a" / "work", probe / "b" / "work"
        try:
            mine.mkdir(parents=True, exist_ok=True)
            other.mkdir(parents=True, exist_ok=True)
            test = f"echo ok > here && test -f here && {'! test -e ' + shlex.quote(str(other)) + ' &&' if kind == 'mounts' else ''} true"
            argv = self._prefix(kind, str(mine), root=str(probe)) + ["sh", "-c", test]
            done = subprocess.run(argv, cwd=mine, capture_output=True, timeout=20, check=False)
            return done.returncode == 0 and (mine / "here").exists()
        except (OSError, subprocess.SubprocessError):
            return False
        finally:
            shutil.rmtree(probe, ignore_errors=True)

    def _prefix(
        self, kind: str, work: str, *, root: str | None = None, runner_mark: str = "/nonexistent"
    ) -> list[str]:
        root = os.path.realpath(root or self.root)
        work = os.path.realpath(work)
        if kind == "seatbelt":
            conclave_dir = os.path.join(work, ".conclave")
            params = {
                "WORK": work,
                "ROOT": root,
                "RUNNER_MARK": runner_mark,
                "CONCLAVE_DIR": conclave_dir,
                "WS_MARK": os.path.join(conclave_dir, "workspace_mark"),
                "VENV": os.path.realpath(sys.prefix),
                "BASE": os.path.realpath(sys.base_prefix),
            }
            return [SANDBOX_EXEC, *(a for k, v in params.items() for a in ("-D", f"{k}={v}")), "-p", SEATBELT]
        if kind == "mounts":
            return [
                shutil.which("unshare") or "unshare",
                "-rnm",
                sys.executable,
                "-I",
                "-S",
                "-c",
                HIDE_OTHERS,
                root,
                work,
            ]
        if kind == "network":
            return [shutil.which("unshare") or "unshare", "-rn"]
        return []

    def _env(self, work: str) -> dict[str, str]:
        return {
            "PATH": f"{os.path.dirname(sys.executable)}:/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin",
            "HOME": work,
            "LANG": "C.UTF-8",
            "TMPDIR": f"{work}/.conclave/tmp",
            "PYTHONDONTWRITEBYTECODE": "1",
            "PYTHONPATH": work,
            "MPLBACKEND": "Agg",
            "MPLCONFIGDIR": f"{work}/.conclave/matplotlib",
        }

    def control_dir(self, handle: dict) -> str:
        return str(Path(handle["work"]).parent / "ctl")

    def work_dir(self, handle: dict) -> str:
        return handle["work"]

    def python(self) -> str:
        return sys.executable

    def runner_config(self, handle: dict) -> dict:
        limits: dict[str, int] = {"RLIMIT_FSIZE": FILE_BYTES}
        if sys.platform != "darwin":
            limits["RLIMIT_AS"] = 2 * _address_space()
        runner_mark = os.path.realpath(handle["work"])
        cfg: dict = {
            "memory_mb": self.memory_mb,
            "python": sys.executable,
            "env": self._env(handle["work"]),
            "runner_prefix": self._prefix(self.confinement, handle["work"], runner_mark=runner_mark),
            "rlimits": limits,
            "cleanup_dir": os.path.realpath(str(Path(handle["work"]).parent)),
            "sandbox_root": os.path.realpath(self.root),
        }
        if self.confinement == "seatbelt":
            cfg["runner_mark"] = runner_mark
        return cfg

    def handle_for(self, sandbox_id: str) -> dict:
        return {"work": str(self.root / sandbox_id / "work")}

    async def create(self, sandbox_id: str, template: str) -> dict:
        handle = self.handle_for(sandbox_id)
        work = Path(handle["work"])
        (work / ".conclave" / "tmp").mkdir(parents=True, exist_ok=True)
        os.chmod(work.parent, 0o700)
        await self._share_font_list(work)
        return handle

    async def _share_font_list(self, work: Path) -> None:
        """matplotlib looks at every font on the machine once and remembers. Do that once per machine, not per sandbox.

        The list is made by our own process and copied in, so no sandbox can change what another one gets.
        """
        shared = self.root / ".matplotlib"
        lists = list(shared.glob("fontlist*.json")) if shared.is_dir() else []
        if lists:
            into = work / ".conclave" / "matplotlib"
            into.mkdir(exist_ok=True)
            for f in lists:
                shutil.copy(f, into / f.name)
        elif self._warming is None:
            env = {
                "PATH": os.environ.get("PATH", ""),
                "HOME": str(shared),
                "MPLCONFIGDIR": str(shared),
                "MPLBACKEND": "Agg",
            }
            shared.mkdir(parents=True, exist_ok=True)
            with contextlib.suppress(OSError):
                self._warming = await asyncio.create_subprocess_exec(
                    sys.executable,
                    "-I",
                    "-c",
                    "import matplotlib.font_manager",
                    env=env,
                    stdin=subprocess.DEVNULL,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )

    async def run(
        self,
        handle: dict,
        script: str,
        timeout: int,
        stdin: str | None = None,
        *,
        trusted: bool = False,
        cpu_seconds: int | None = None,
    ) -> ExecResult:
        work = handle["work"]
        argv = ["sh", "-c", script]
        if not trusted:
            argv = [*self._prefix(self.confinement, work), *argv]
        cpu = cpu_seconds or timeout + 5
        try:
            proc = await asyncio.create_subprocess_exec(
                *argv,
                cwd=work,
                env=self._env(work),
                stdin=asyncio.subprocess.PIPE if stdin is not None else asyncio.subprocess.DEVNULL,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE,
                start_new_session=True,
                preexec_fn=(lambda: None) if trusted else (lambda: _limits(cpu)),
            )
        except FileNotFoundError as exc:
            if not os.path.isdir(work):
                log.warning("local sandbox workspace missing: %s", work)
                raise ExecHandshakeError("sandbox exec handshake failed") from exc
            raise

        def kill() -> None:
            with contextlib.suppress(ProcessLookupError, PermissionError):
                os.killpg(proc.pid, signal.SIGKILL)

        try:
            out, err, cut = await collect(proc, stdin, timeout, kill)
            if cut == "size":
                return ExecResult(1, "", TOO_MUCH)
            if cut:
                return ExecResult(
                    -9, out.decode(errors="replace"), err.decode(errors="replace"), timed_out=True
                )
        finally:
            if not trusted and cpu_seconds is None:
                kill()
        return ExecResult(proc.returncode or 0, out.decode(errors="replace"), err.decode(errors="replace"))

    def _inside(self, work: str) -> list[int]:
        """Processes confined to this sandbox, including any that left their group or gave themselves another name."""
        if sys.platform == "darwin":
            return _seatbelt_pids(os.path.realpath(work), os.path.realpath(self.root))
        mark = b"HOME=" + work.encode() + b"\0"
        out = []
        for name in os.listdir("/proc") if os.path.isdir("/proc") else []:
            if name.isdigit():
                with contextlib.suppress(OSError):
                    if mark in Path("/proc", name, "environ").read_bytes() + b"\0":
                        out.append(int(name))
        return out

    def owns(self, handle: dict) -> bool:
        raw = handle.get("work") if isinstance(handle, dict) else None
        if not raw:
            return False
        work = Path(raw)
        return work.parent.parent == self.root and bool(work.parent.name)

    async def alive(self, handle: dict) -> bool:
        if not self.owns(handle):
            return False
        return Path(handle["work"]).is_dir()

    def _ctl_ended(self, handle: dict) -> bool:
        return Path(self.control_dir(handle), "ended").exists()

    @staticmethod
    def _write_mark_sync(work: str, mark: str) -> None:
        marks.write_mark(work, mark)

    @staticmethod
    def _check_mark_sync(work: str, expected_mark: str) -> bool:
        return marks.check_mark(work, "", expected_mark) == "ok"

    async def write_workspace_mark(self, handle: dict, mark: str) -> None:
        await asyncio.to_thread(self._write_mark_sync, handle["work"], mark)

    async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
        if not await self.alive(handle) or self._ctl_ended(handle):
            return False
        return await asyncio.to_thread(self._check_mark_sync, handle["work"], expected_mark)

    async def list_sandboxes(self) -> list[tuple[str, dict]]:
        if not self.root.is_dir():
            return []
        return [
            (entry.name, self.handle_for(entry.name))
            for entry in self.root.iterdir()
            if entry.is_dir() and not entry.is_symlink() and not entry.name.startswith(".")
        ]

    async def destroy(self, handle: dict) -> None:
        work = Path(handle["work"])
        if work.parent.parent != self.root or not work.parent.name:
            raise ValueError("not one of ours")
        if work.parent.exists():
            await self.stop_processes(handle)
            await asyncio.to_thread(self._unlock_tree_safe, work.parent)
        await asyncio.to_thread(shutil.rmtree, work.parent, True)
        if work.parent.exists():
            raise RuntimeError("the sandbox's folder could not be deleted")


def _seatbelt_pids(work: str, root: str) -> list[int]:
    """Ask the kernel which processes may read ``work`` but not the folder it sits in. Only this sandbox's own can."""
    libc = ctypes.CDLL(None, use_errno=True)
    libc.sandbox_check.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int]
    no_report = 0x40000000
    path_filter = 1

    def denied(pid: int, path: str) -> bool:
        return libc.sandbox_check(pid, b"file-read-data", path_filter | no_report, path.encode()) == 1

    count = libc.proc_listallpids(None, 0)
    pids = (ctypes.c_int * (count + 200))()
    count = libc.proc_listallpids(pids, ctypes.sizeof(pids))
    return [p for p in pids[:count] if p > 1 and denied(p, root) and not denied(p, work)]
