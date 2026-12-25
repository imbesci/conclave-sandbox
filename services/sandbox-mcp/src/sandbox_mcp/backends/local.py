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
import hashlib
import hmac
import logging
import os
import resource
import shlex
import shutil
import signal
import stat
import subprocess
import sys
import time
import uuid
from pathlib import Path
from typing import TYPE_CHECKING

from ..snapshots import STREAM_CHUNK, SnapshotChanged
from .base import (
    TOO_MUCH,
    UNREADABLE_NAME,
    Backend,
    ExecResult,
    SandboxPathError,
    collect,
    readable_name,
    safe_path,
)

if TYPE_CHECKING:
    from ..snapshots import SnapshotStore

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
(deny file-write* (literal (param "WS_MARK")))
(deny file-write-unlink file-write-mode (literal (param "CONCLAVE_DIR")))
(deny file-read-data (subpath "/Users") (subpath "/Volumes") (subpath "/private/tmp") (subpath "/private/var/tmp") (subpath "/private/var/folders") (subpath "/Library/Keychains"))
(deny file-read* file-read-data file-read-metadata (subpath (param "ROOT")))
(allow file-read* file-read-data file-read-metadata (subpath (param "WORK")))
(deny file-read* file-read-data (literal (param "WS_MARK")))
(deny file-read-xattr (literal (param "RUNNER_MARK")))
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

    def _prefix(self, kind: str, work: str, *, root: str | None = None, runner_mark: str = "/nonexistent") -> list[str]:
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
            # macOS returns EPERM (PermissionError) when signaling a process group whose leader is already exiting/zombie.
            with contextlib.suppress(ProcessLookupError, PermissionError):
                os.killpg(proc.pid, signal.SIGKILL)

        try:
            out, err, cut = await collect(proc, stdin, timeout, kill)
            if cut == "size":
                return ExecResult(1, "", TOO_MUCH)
            if cut:
                return ExecResult(-9, out.decode(errors="replace"), err.decode(errors="replace"), timed_out=True)
        finally:
            # A foreground command (cpu_seconds is None) must not leave stray background processes running after it ends.
            if not trusted and cpu_seconds is None:
                kill()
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
        flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
        root = os.open(work, flags)
        cdir = -1
        fd = -1
        try:
            with contextlib.suppress(FileExistsError):
                os.mkdir(".conclave", 0o755, dir_fd=root)
            cdir = os.open(".conclave", flags, dir_fd=root)
            with contextlib.suppress(FileNotFoundError):
                st = os.lstat("workspace_mark", dir_fd=cdir)
                if stat.S_ISLNK(st.st_mode):
                    os.unlink("workspace_mark", dir_fd=cdir)
                else:
                    os.chmod("workspace_mark", 0o600, dir_fd=cdir)
            tmp = f".workspace_mark.{uuid.uuid4().hex[:8]}"
            fd = os.open(tmp, os.O_CREAT | os.O_EXCL | os.O_WRONLY | os.O_NOFOLLOW, 0o600, dir_fd=cdir)
            os.write(fd, (mark + "\n").encode("ascii"))
            os.fchmod(fd, 0o444)
            os.close(fd)
            fd = -1
            os.replace(tmp, "workspace_mark", src_dir_fd=cdir, dst_dir_fd=cdir)
        finally:
            if fd >= 0:
                os.close(fd)
            if cdir >= 0:
                os.close(cdir)
            os.close(root)

    @staticmethod
    def _check_mark_sync(work: str, expected_mark: str) -> bool:
        if not expected_mark:
            return True
        flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
        root = cdir = fd = -1
        try:
            root = os.open(work, flags)
            cdir = os.open(".conclave", flags, dir_fd=root)
            fd = os.open("workspace_mark", os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cdir)
            st = os.fstat(fd)
            if not stat.S_ISREG(st.st_mode) or st.st_size > 256:
                return False
            actual = os.read(fd, 256).decode("utf-8", "replace").strip()
            return hmac.compare_digest(actual, expected_mark)
        except OSError:
            return False
        finally:
            for f in (fd, cdir, root):
                if f >= 0:
                    with contextlib.suppress(OSError):
                        os.close(f)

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

    # Fast, symlink-safe in-process workspace scan, streaming upload, and restore.

    def _open_for_write(self, work: str) -> tuple[set[int], set[tuple[int, int]]]:
        """Inodes (and (dev, ino) pairs on Linux) currently open for writing by any process in this sandbox."""
        pids = self._inside(work)
        if not pids:
            return set(), set()
        if sys.platform == "darwin":
            open_inos: set[int] = set()
            try:
                r = subprocess.run(
                    ["lsof", "-n", "-P", "-F", "fai", "-p", ",".join(str(p) for p in pids)],
                    capture_output=True,
                    text=True,
                    timeout=5,
                    check=False,
                )
            except (OSError, subprocess.SubprocessError):
                return open_inos, set()
            acc = ""
            ino: int | None = None

            def flush() -> None:
                if acc in ("w", "u") and ino is not None:
                    open_inos.add(ino)

            for line in r.stdout.splitlines():
                if not line:
                    continue
                tag, val = line[0], line[1:]
                if tag in ("p", "f"):
                    flush()
                    acc, ino = "", None
                elif tag == "a":
                    acc = val[:1]
                elif tag == "i":
                    with contextlib.suppress(ValueError):
                        ino = int(val)
            flush()
            return open_inos, set()

        dev_inos: set[tuple[int, int]] = set()
        for pid in pids:
            fd_dir = f"/proc/{pid}/fd"
            info_dir = f"/proc/{pid}/fdinfo"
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
                            dev_inos.add((st.st_dev, st.st_ino))
                except (OSError, ValueError):
                    continue
        return set(), dev_inos

    @staticmethod
    def _open_rel_file_safe(work: str, rel_path: str) -> tuple[int, int, str]:
        """Walk ``rel_path`` under ``work`` with ``O_DIRECTORY | O_NOFOLLOW`` and open leaf with ``O_NOFOLLOW | O_NONBLOCK``."""
        rel = safe_path(rel_path)
        parts = [p for p in rel.split("/") if p and p != "."]
        if not parts or parts[0] == ".conclave":
            raise SandboxPathError("paths must stay inside the work folder")
        cur = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
        try:
            for part in parts[:-1]:
                nxt = os.open(part, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                os.close(cur)
                cur = nxt
            leaf = parts[-1]
            fd = os.open(leaf, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cur)
            return fd, cur, leaf
        except Exception:
            os.close(cur)
            raise

    def _scan_work_sync(
        self,
        work: str,
        known: dict[str, dict],
        max_files: int,
        max_file_bytes: int,
        interim: bool,
        settle_seconds: float,
        check_open_write: bool,
        own_paths: set[str],
        expected_mark: str = "",
        ended: bool = False,
    ) -> dict:
        if ended or (expected_mark and not self._check_mark_sync(work, expected_mark)):
            return {
                "unchanged": {},
                "changed": [],
                "deleted": [],
                "unstable": [],
                "over_limit": [],
                "workspace_lost": True,
            }
        now_ns = time.time_ns()
        settle_ns = int(max(0.0, settle_seconds) * 1_000_000_000)
        hard_cap = max(max_files * 4, 20_000)
        seen: list[tuple[str, int, int, int, int, int]] = []

        def walk(dfd: int, prefix: str) -> None:
            if len(seen) >= hard_cap:
                return
            try:
                with os.scandir(dfd) as it:
                    entries = sorted(it, key=lambda e: e.name)
            except OSError:
                return
            for entry in entries:
                if len(seen) >= hard_cap:
                    break
                name = entry.name
                if (not prefix and name == ".conclave") or name == "__pycache__":
                    continue
                shown = readable_name(name)
                if shown is not None:
                    over_limit.append((f"{prefix}/{shown}" if prefix else shown, UNREADABLE_NAME))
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
                        walk(sub, rel)
                    finally:
                        os.close(sub)
                elif stat.S_ISREG(st.st_mode):
                    seen.append((rel, st.st_size, st.st_mtime_ns, st.st_mode & 0o777, st.st_dev, st.st_ino))

        over_limit: list[tuple[str, str]] = []
        root_fd = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
        try:
            walk(root_fd, "")
        finally:
            os.close(root_fd)

        if len(seen) > max_files:
            seen.sort(key=lambda x: (x[1], x[0]))
            for rel, *_ in seen[max_files:]:
                over_limit.append((rel, "exceeds file count limit"))
            seen = seen[:max_files]
        seen.sort(key=lambda x: x[0])

        unchanged: dict[str, dict] = {}
        candidates: list[tuple[str, int, int, int, int, int]] = []
        seen_paths: set[str] = set()
        for item in seen:
            rel, size, mtime_ns, mode, dev, ino = item
            seen_paths.add(rel)
            prev = known.get(rel)
            if (
                prev is not None
                and int(prev.get("bytes", -1)) == size
                and int(prev.get("mtime_ns", -1)) == mtime_ns
            ):
                unchanged[rel] = prev
            else:
                candidates.append(item)

        open_inos: set[int] = set()
        open_dev_inos: set[tuple[int, int]] = set()
        if check_open_write and candidates:
            open_inos, open_dev_inos = self._open_for_write(work)

        changed: list[dict] = []
        unstable: list[str] = []
        for rel, size, mtime_ns, mode, dev, ino in candidates:
            if check_open_write and (ino in open_inos or (dev, ino) in open_dev_inos):
                unstable.append(rel)
                continue
            if (interim or (check_open_write and rel not in own_paths)) and (now_ns - mtime_ns) < settle_ns:
                unstable.append(rel)
                continue
            if size > max_file_bytes:
                over_limit.append((rel, f"exceeds {max_file_bytes // 1_000_000} MB file size limit"))
                continue
            changed.append({"path": rel, "bytes": size, "mtime_ns": mtime_ns, "mode": mode, "sha256": None})

        if expected_mark and not self._check_mark_sync(work, expected_mark):
            return {
                "unchanged": {},
                "changed": [],
                "deleted": [],
                "unstable": [],
                "over_limit": [],
                "workspace_lost": True,
            }
        deleted = sorted(p for p in known if p not in seen_paths)
        return {
            "unchanged": unchanged,
            "changed": changed,
            "deleted": deleted,
            "unstable": unstable,
            "over_limit": over_limit,
            "workspace_lost": False,
        }

    async def scan_work(
        self,
        handle: dict,
        known: dict[str, dict],
        *,
        max_files: int = 5000,
        max_file_bytes: int = 150_000_000,
        interim: bool = False,
        settle_seconds: float = 0.35,
        check_open_write: bool | None = None,
        own_paths: set[str] | None = None,
        expected_mark: str = "",
    ) -> dict:
        check_open = interim if check_open_write is None else bool(check_open_write)
        return await asyncio.to_thread(
            self._scan_work_sync,
            handle["work"],
            known or {},
            max_files,
            max_file_bytes,
            interim,
            settle_seconds,
            check_open,
            set(own_paths or ()),
            expected_mark,
            self._ctl_ended(handle),
        )

    def _hash_work_file_sync(
        self, work: str, rel_path: str, expected_size: int, expected_mtime_ns: int, max_bytes: int
    ) -> dict | None:
        try:
            fd, parent_fd, leaf = self._open_rel_file_safe(work, rel_path)
        except OSError:
            return None
        try:
            st1 = os.fstat(fd)
            if (
                not stat.S_ISREG(st1.st_mode)
                or st1.st_size != expected_size
                or st1.st_mtime_ns != expected_mtime_ns
                or st1.st_size > max_bytes
            ):
                return None
            h = hashlib.sha256()
            total = 0
            while True:
                chunk = os.read(fd, STREAM_CHUNK)
                if not chunk:
                    break
                total += len(chunk)
                if total > max_bytes:
                    return None
                h.update(chunk)
            st2 = os.fstat(fd)
            stl = os.lstat(leaf, dir_fd=parent_fd)
            if (
                total != expected_size
                or st2.st_size != expected_size
                or st2.st_mtime_ns != expected_mtime_ns
                or st2.st_ino != st1.st_ino
                or stl.st_ino != st1.st_ino
            ):
                return None
            return {
                "sha256": h.hexdigest(),
                "bytes": expected_size,
                "mtime_ns": expected_mtime_ns,
                "mode": st1.st_mode & 0o777,
            }
        except OSError:
            return None
        finally:
            os.close(fd)
            os.close(parent_fd)

    async def hash_work_file(
        self, handle: dict, rel_path: str, *, expected_size: int, expected_mtime_ns: int, max_bytes: int
    ) -> dict | None:
        return await asyncio.to_thread(
            self._hash_work_file_sync, handle["work"], rel_path, expected_size, expected_mtime_ns, max_bytes
        )

    async def upload_work_file(
        self,
        handle: dict,
        rel_path: str,
        *,
        expected_sha: str,
        expected_size: int,
        expected_mtime_ns: int,
        max_bytes: int,
        snapshots: SnapshotStore,
        uri: str,
        space: str,
        on_progress=None,
    ) -> bool:
        try:
            fd, parent_fd, leaf = self._open_rel_file_safe(handle["work"], rel_path)
        except OSError:
            return False
        try:
            st1 = os.fstat(fd)
            if (
                not stat.S_ISREG(st1.st_mode)
                or st1.st_size != expected_size
                or st1.st_mtime_ns != expected_mtime_ns
                or st1.st_size > max_bytes
            ):
                return False
            try:
                got_sha, total = await snapshots.save_fd(
                    uri, space, fd, expected_sha=expected_sha, max_bytes=max_bytes
                )
            except SnapshotChanged:
                return False
            st2 = os.fstat(fd)
            stl = os.lstat(leaf, dir_fd=parent_fd)
            ok = (
                got_sha == expected_sha
                and total == expected_size
                and st2.st_size == expected_size
                and st2.st_mtime_ns == expected_mtime_ns
                and st2.st_ino == st1.st_ino
                and stl.st_ino == st1.st_ino
            )
            if ok and on_progress is not None:
                await on_progress()
            return ok
        finally:
            os.close(fd)
            os.close(parent_fd)

    async def upload_work_files_batch(
        self,
        handle: dict,
        entries: list[dict],
        *,
        max_bytes: int,
        snapshots: SnapshotStore,
        space: str,
        on_progress=None,
        retry=None,
    ) -> dict[str, tuple[str, str]]:
        """In-process upload for local workspaces (no exec/tar overhead), still invoking ``on_progress`` per file."""
        results: dict[str, tuple[str, str]] = {}
        for entry in entries:
            sha = str(entry["sha256"])
            uri = str(entry["uri"])

            async def _one(e=entry, s=sha, u=uri) -> bool:
                return await self.upload_work_file(
                    handle,
                    str(e["path"]),
                    expected_sha=s,
                    expected_size=int(e["bytes"]),
                    expected_mtime_ns=int(e["mtime_ns"]),
                    max_bytes=max_bytes,
                    snapshots=snapshots,
                    uri=u,
                    space=space,
                    on_progress=on_progress,
                )

            try:
                ok = await (retry(_one) if retry is not None else _one())
            except Exception as exc:  # noqa: BLE001
                results[sha] = ("error", str(exc)[:200] or type(exc).__name__)
                continue
            results[sha] = ("ok", "") if ok else ("unstable", "file changed while saving")
        return results

    async def restore_work_file(
        self,
        handle: dict,
        rel_path: str,
        *,
        uri: str,
        sha256: str,
        mtime_ns: int,
        mode: int,
        snapshots: SnapshotStore,
        on_progress=None,
    ) -> None:
        rel = safe_path(rel_path)
        parts = [p for p in rel.split("/") if p and p != "."]
        if not parts or parts[0] == ".conclave":
            raise SandboxPathError("cannot restore into .conclave")
        safe_mode = (int(mode) & 0o700) | 0o600
        work = handle["work"]
        cur = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
        tmp_name = f".restore-{uuid.uuid4().hex[:12]}"
        fd: int | None = None
        try:
            for part in parts[:-1]:
                with contextlib.suppress(FileExistsError):
                    os.mkdir(part, 0o755, dir_fd=cur)
                nxt = os.open(part, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                os.close(cur)
                cur = nxt
            leaf = parts[-1]
            with contextlib.suppress(FileNotFoundError):
                if stat.S_ISLNK(os.lstat(leaf, dir_fd=cur).st_mode):
                    raise SandboxPathError("refusing symlink target")
            fd = os.open(tmp_name, os.O_CREAT | os.O_EXCL | os.O_WRONLY | os.O_NOFOLLOW, 0o600, dir_fd=cur)
            try:
                await snapshots.load_to_fd(uri, sha256, fd)
                os.fchmod(fd, safe_mode)
                if mtime_ns > 0:
                    os.utime(fd, ns=(int(mtime_ns), int(mtime_ns)))
                os.close(fd)
                fd = None
                os.replace(tmp_name, leaf, src_dir_fd=cur, dst_dir_fd=cur)
            except Exception:
                if fd is not None:
                    os.close(fd)
                    fd = None
                with contextlib.suppress(OSError):
                    os.unlink(tmp_name, dir_fd=cur)
                raise
        finally:
            if fd is not None:
                os.close(fd)
            os.close(cur)
        if on_progress is not None:
            await on_progress()

    async def restore_work_files_batch(
        self,
        handle: dict,
        items: list[dict],
        *,
        snapshots: SnapshotStore,
        on_progress=None,
    ) -> tuple[list[str], list[str]]:
        """In-process restore for local workspaces, invoking ``on_progress`` as each file finishes."""
        from ..snapshots import SnapshotMissing

        restored: list[str] = []
        missing: list[str] = []
        for item in items:
            rel = str(item["path"])
            try:
                await self.restore_work_file(
                    handle,
                    rel,
                    uri=str(item["uri"]),
                    sha256=str(item["sha256"]),
                    mtime_ns=int(item.get("mtime_ns") or 0),
                    mode=int(item.get("mode") or 0o644),
                    snapshots=snapshots,
                    on_progress=on_progress,
                )
                restored.append(rel)
            except SnapshotMissing:
                missing.append(rel)
        return restored, missing

    @staticmethod
    def _unlock_tree_safe(root_dir: Path) -> None:
        """Make non-symlink directories inside ``root_dir`` owner-writable so ``rmtree`` can wipe chmod-0500/0000 trees."""
        with contextlib.suppress(OSError):
            os.chmod(root_dir, 0o700)

        def walk(dfd: int) -> None:
            try:
                with os.scandir(dfd) as it:
                    names = [e.name for e in it]
            except OSError:
                return
            for name in names:
                try:
                    st = os.lstat(name, dir_fd=dfd)
                except OSError:
                    continue
                if stat.S_ISDIR(st.st_mode):
                    with contextlib.suppress(OSError):
                        os.chmod(name, 0o700, dir_fd=dfd)
                    try:
                        sub = os.open(name, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=dfd)
                    except OSError:
                        continue
                    try:
                        walk(sub)
                    finally:
                        os.close(sub)

        try:
            root_fd = os.open(root_dir, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
        except OSError:
            return
        try:
            walk(root_fd)
        finally:
            os.close(root_fd)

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
    libc.sandbox_check.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int]  # the rest is variadic
    no_report = 0x40000000
    path_filter = 1

    def denied(pid: int, path: str) -> bool:
        return libc.sandbox_check(pid, b"file-read-data", path_filter | no_report, path.encode()) == 1

    count = libc.proc_listallpids(None, 0)
    pids = (ctypes.c_int * (count + 200))()
    count = libc.proc_listallpids(pids, ctypes.sizeof(pids))
    return [p for p in pids[:count] if p > 1 and denied(p, root) and not denied(p, work)]
