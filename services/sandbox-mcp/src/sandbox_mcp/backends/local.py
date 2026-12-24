"""Local development backend: a folder per sandbox and a subprocess per command.

It exists to run the stack and the tests on a laptop with the same rules as a real sandbox. On macOS a seatbelt profile
keeps session code to its own folder: no network, no other sandbox, no home folder, no signals to anything outside. On
Linux a user namespace drops the network and, where the system allows it, a mount namespace hides the other sandboxes.
CPU time, memory and file size are capped and the environment starts empty.

It shares the machine's kernel and user, so use the Docker or Kubernetes backend for anything shared.
"""

from __future__ import annotations

import asyncio
import contextlib
import ctypes
import functools
import logging
import os
import resource
import shlex
import shutil
import signal
import subprocess
import sys
from pathlib import Path

from .base import Backend, ExecResult

log = logging.getLogger("conclave.sandbox.local")
SANDBOX_EXEC = "/usr/bin/sandbox-exec"

# Rules on the narrower operation win whatever their order, so reads are denied and allowed on the same operations.
# Starting Python from a virtual environment follows links, hence the last read rule.
SEATBELT = """
(version 1)
(allow default)
(deny network*)
(deny file-write*)
(allow file-write* (subpath (param "WORK")) (literal "/dev/null") (literal "/dev/zero") (literal "/dev/tty") (subpath "/dev/fd"))
(deny file-read-data (subpath "/Users") (subpath "/Volumes") (subpath "/private/tmp") (subpath "/private/var/folders") (subpath "/Library/Keychains"))
(deny file-read* file-read-data file-read-metadata (subpath (param "ROOT")))
(allow file-read* file-read-data file-read-metadata (subpath (param "WORK")))
(allow file-read-data (subpath (param "VENV")) (subpath (param "BASE")) (vnode-type SYMLINK))
(deny signal)
(allow signal (target same-sandbox))
(deny process-info*)
(allow process-info* (target same-sandbox))
(deny mach-lookup (global-name "com.apple.pasteboard.1") (global-name "com.apple.SecurityServer") (global-name "com.apple.securityd.xpc"))
(deny appleevent-send)
""".strip()

# Linux, inside `unshare -rnm`: cover the sandboxes' folder with an empty one, put only our own work folder back, and give
# up every capability so that session code can't take the cover off again.
HIDE_OTHERS = """
import ctypes, os, sys
root, work = sys.argv[1:3]
libc = ctypes.CDLL(None, use_errno=True)
def mount(src, dst, kind, flags, data=None):
    enc = lambda v: v and v.encode()
    if libc.mount(enc(src), enc(dst), enc(kind), ctypes.c_ulong(flags), enc(data)):
        raise OSError(ctypes.get_errno(), "mount " + dst)
fd = os.open(work, os.O_PATH | os.O_DIRECTORY)
mount("none", "/", None, 16384 | 262144)
mount("none", root, "tmpfs", 0, "mode=755,size=1m")
os.makedirs(work)
mount(f"/proc/self/fd/{fd}", work, None, 4096)
mount("none", root, None, 32 | 1)
os.close(fd)
os.chdir(work)
for cap in range(64):
    libc.prctl(24, cap, 0, 0, 0)
libc.prctl(38, 1, 0, 0, 0)
os.execvp(sys.argv[3], sys.argv[3:])
""".strip()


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
    # On macOS arm64, dyld's shared cache maps >2 GiB virtual memory; RLIMIT_AS causes immediate exec failures.
    if sys.platform != "darwin":
        _set_clamped(resource.RLIMIT_AS, _address_space())
    _set_clamped(resource.RLIMIT_FSIZE, FILE_BYTES)


class LocalBackend(Backend):
    name = "local"
    memory_mb = int(os.environ.get("CONCLAVE_SANDBOX_PYTHON_MEMORY_MB", "2000"))

    def __init__(self, root: str | None = None) -> None:
        self.root = Path(root or os.environ.get("CONCLAVE_SANDBOX_ROOT", "/tmp/conclave-sandboxes"))
        self.isolate_net = os.environ.get("CONCLAVE_SANDBOX_LOCAL_NET", "none") == "none"
        self._warming: asyncio.subprocess.Process | None = None

    # Confinement

    @functools.cached_property
    def confinement(self) -> str:
        """``seatbelt``, ``mounts`` (Linux, other sandboxes hidden), ``network`` (Linux, network only) or ``none``."""
        if not self.isolate_net:
            return "none"
        if sys.platform == "darwin":
            return "seatbelt" if os.access(SANDBOX_EXEC, os.X_OK) else "none"
        if not shutil.which("unshare"):
            return "none"
        for kind in ("mounts", "network"):
            if self._works(kind):
                return kind
        log.warning("no user namespaces here: local sandboxes are not cut off from the network")
        return "none"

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

    def _prefix(self, kind: str, work: str, *, root: str | None = None) -> list[str]:
        root = os.path.realpath(root or self.root)
        work = os.path.realpath(work)
        if kind == "seatbelt":
            params = {
                "WORK": work,
                "ROOT": root,
                "VENV": os.path.realpath(sys.prefix),
                "BASE": os.path.realpath(sys.base_prefix),
            }
            return [SANDBOX_EXEC, *(a for k, v in params.items() for a in ("-D", f"{k}={v}")), "-p", SEATBELT]
        if kind == "mounts":
            return [
                shutil.which("unshare") or "unshare",
                "-rnm", sys.executable, "-I", "-S", "-c", HIDE_OTHERS, root, work,
            ]  # fmt: skip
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
            limits["RLIMIT_AS"] = 2 * _address_space()  # reserved, not used; the supervisor watches what is used
        return {
            "memory_mb": self.memory_mb,
            "python": sys.executable,
            "env": self._env(handle["work"]),
            "runner_prefix": self._prefix(self.confinement, handle["work"]),
            "rlimits": limits,
        }

    # The sandbox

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
            env = {"PATH": os.environ.get("PATH", ""), "HOME": str(shared), "MPLCONFIGDIR": str(shared), "MPLBACKEND": "Agg"}
            shared.mkdir(parents=True, exist_ok=True)
            with contextlib.suppress(OSError):
                self._warming = await asyncio.create_subprocess_exec(
                    sys.executable, "-I", "-c", "import matplotlib.font_manager",
                    env=env, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                )  # fmt: skip

    async def run(
        self, handle: dict, script: str, timeout: int, stdin: str | None = None, *,
        trusted: bool = False, cpu_seconds: int | None = None,
    ) -> ExecResult:  # fmt: skip
        work = handle["work"]
        argv = ["sh", "-c", script]
        if not trusted:
            argv = [*self._prefix(self.confinement, work), *argv]
        # A supervisor outlives the command that starts it, so our own two commands get no CPU limit to pass on.
        cpu = cpu_seconds or timeout + 5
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

        def kill() -> None:
            with contextlib.suppress(ProcessLookupError):
                os.killpg(proc.pid, signal.SIGKILL)

        try:
            out, err = await asyncio.wait_for(proc.communicate(stdin.encode() if stdin is not None else None), timeout)
        except TimeoutError:
            kill()
            out, err = await proc.communicate()
            return ExecResult(-9, out.decode(errors="replace"), err.decode(errors="replace"), timed_out=True)
        except asyncio.CancelledError:
            kill()
            raise
        return ExecResult(proc.returncode or 0, out.decode(errors="replace"), err.decode(errors="replace"))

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
                ["/bin/ps", "-ww", "-o", "command=", "-p", str(pid)], capture_output=True, text=True, timeout=10, check=False
            ).stdout
        except (OSError, ValueError, subprocess.SubprocessError):
            return
        if control in told:  # process numbers are used again; make sure it is still ours
            with contextlib.suppress(OSError):
                os.kill(pid, signal.SIGKILL)
        with contextlib.suppress(OSError):
            os.unlink(Path(control, "pid"))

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

    async def destroy(self, handle: dict) -> None:
        work = Path(handle["work"])
        if work.parent.parent != self.root or not work.parent.name:
            raise ValueError("not one of ours")
        if work.parent.exists():
            await self.stop_processes(handle)
        await asyncio.to_thread(shutil.rmtree, work.parent, True)
        if work.parent.exists():
            raise RuntimeError("the sandbox's folder could not be deleted")


def _seatbelt_pids(work: str, root: str) -> list[int]:
    """Ask the kernel which processes may read ``work`` but not the folder it sits in. Only this sandbox's own can."""
    libc = ctypes.CDLL(None, use_errno=True)
    libc.sandbox_check.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int]  # the rest is variadic
    no_report = 0x40000000
    path_filter = 1

    def denied(pid: int, path: str) -> bool:
        return libc.sandbox_check(pid, b"file-read-data", path_filter | no_report, path.encode()) == 1

    count = libc.proc_listallpids(None, 0)
    pids = (ctypes.c_int * (count + 200))()
    count = libc.proc_listallpids(pids, ctypes.sizeof(pids))
    return [p for p in pids[:count] if p > 1 and denied(p, root) and not denied(p, work)]
