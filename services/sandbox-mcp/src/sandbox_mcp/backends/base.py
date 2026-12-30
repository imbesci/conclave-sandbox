"""What every sandbox backend provides, and the remote recipes they share.

Backends only need to create, run a command, and destroy. Remote filesystem operations ship ``fs_ops.py`` + JSON
arguments over exact-byte-length stdin so the same symlink-safe logic runs locally, over ``docker exec``, and over
the open-stdin Kubernetes exec API with zero code duplication.
"""

from __future__ import annotations

import asyncio
import base64
import contextlib
import functools
import hashlib
import io
import json
import os
import posixpath
import shlex
import tarfile
import tempfile
import uuid
from abc import ABC, abstractmethod
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Any

from .fs_ops import UNREADABLE_NAME, readable_name

if TYPE_CHECKING:
    from ..snapshots import SnapshotStore

WORKDIR = "/work"
MAX_OUTPUT = 20_000
PART_BYTES = 4_000_000
SMALL_FILE_BYTES = 1_000_000
BATCH_MAX_FILES = 500
JOB_CPU_SECONDS = 8 * 3600
MAX_EXPORT_BYTES = int(os.environ.get("CONCLAVE_SANDBOX_MAX_EXPORT_BYTES", str(10_000_000)))
#: The most this server takes from one stream of one command. Far above what our own recipes print (files as base64), so
#: only something that floods the channel meets it; without it one command could use up the server's memory.
MAX_STREAM_BYTES = max(64_000_000, MAX_EXPORT_BYTES * 2)
TOO_MUCH = f"The command printed more than {MAX_STREAM_BYTES // 1_000_000} MB, so its output was cut off."
#: Of a person's or an agent's command, each stream keeps this many bytes from its start and from its end.
KEEP_BYTES = MAX_OUTPUT * 2
#: Killed for running out of time, as `timeout -s KILL` and as the local backend say it.
KILLED = (137, -9)

# Runs a command inside the sandbox and passes on only the start and the end of what it prints, so a command that prints
# for minutes costs the server nothing. The start goes out as it comes, the end once the command is done or out of time.
# It stays in the command's process group: whatever stops the group stops both.
_LIMITED = """
import os, selectors, signal, subprocess, sys, time
command, seconds, keep = sys.argv[1], float(sys.argv[2]), int(sys.argv[3])
until = time.monotonic() + seconds
def put(fd, data):
    while data:
        data = data[os.write(fd, data):]
p = subprocess.Popen(["sh", "-c", command], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
sel = selectors.DefaultSelector()
ends = {}
for pipe, fd in ((p.stdout, 1), (p.stderr, 2)):
    sel.register(pipe, selectors.EVENT_READ, fd)
    ends[fd] = [keep, bytearray(), False]
def finish():
    for fd, (_, tail, cut) in ends.items():
        put(fd, (b"\\n...[clipped]...\\n" if cut else b"") + bytes(tail[-keep:]))
late = False
while sel.get_map() and not late:
    for key, _ in sel.select(max(0, min(1, until - time.monotonic()))):
        data = os.read(key.fd, 65536)
        if not data:
            sel.unregister(key.fileobj)
            continue
        end = ends[key.data]
        now, rest = data[:end[0]], data[end[0]:]
        end[0] -= len(now)
        put(key.data, now)
        end[1] += rest
        if len(end[1]) > keep + 65536:
            end[2] = True
            del end[1][:-keep]
    late = time.monotonic() >= until
if not late:
    try:
        p.wait(max(0.01, until - time.monotonic()))
    except subprocess.TimeoutExpired:
        late = True
for end in ends.values():
    end[2] = end[2] or len(end[1]) > keep
finish()
if late:
    os.killpg(0, signal.SIGKILL)
os._exit(p.returncode if p.returncode >= 0 else 128 - p.returncode)
"""

# Exact-byte-length bootstrap for remote fs_ops execution (never blocks on open-stdin K8s exec WebSockets).
_FS_BOOTSTRAP = (
    "import json,sys\n"
    "def rd(n):\n"
    " c=[];g=0\n"
    " while g<n:\n"
    "  p=sys.stdin.buffer.read(n-g)\n"
    "  if not p:break\n"
    "  c.append(p);g+=len(p)\n"
    " return b''.join(c)\n"
    "ns={'__name__':'fs_ops'}\n"
    "exec(compile(rd(int(sys.argv[1])),'fs_ops.py','exec'),ns)\n"
    "try:\n"
    " res=ns['dispatch_remote'](sys.argv[3],json.loads(rd(int(sys.argv[2]))))\n"
    " sys.stdout.write(json.dumps(res))\n"
    "except ns['FsPathError'] as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(4)\n"
    "except FileNotFoundError as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(2)\n"
    "except ValueError as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(3)\n"
    "except Exception as e:\n"
    " sys.stderr.write(type(e).__name__+': '+str(e)+'\\n');sys.exit(1)\n"
)


_PREBAKED_MISMATCH_EXIT = 77
_PREBAKED_LATCH_MAX = 512
_S3_BATCH_CONCURRENCY = 16

# Fast-path bootstrap executing pre-baked fs_ops.py ONLY when explicitly configured, owned by root (st_uid == 0),
# non-writable by group/other, non-symlink (O_NOFOLLOW), and its actual bytes match the expected SHA-256.
# Exits 77 on any verification mismatch so the server transparently falls back to stdin shipping.
_FS_PREBAKED_BOOTSTRAP = (
    "import hashlib,json,os,stat,sys\n"
    "d,want,n,op=sys.argv[1],sys.argv[2],int(sys.argv[3]),sys.argv[4]\n"
    "try:\n"
    " dst=os.lstat(d)\n"
    "except OSError:\n"
    " sys.exit(77)\n"
    "if not stat.S_ISDIR(dst.st_mode) or dst.st_uid!=0 or (dst.st_mode&0o022):sys.exit(77)\n"
    "fp=os.path.join(d,'fs_ops.py')\n"
    "try:\n"
    " fd=os.open(fp,os.O_RDONLY|getattr(os,'O_NOFOLLOW',0))\n"
    "except OSError:\n"
    " sys.exit(77)\n"
    "try:\n"
    " fst=os.fstat(fd)\n"
    " if not stat.S_ISREG(fst.st_mode) or fst.st_uid!=0 or (fst.st_mode&0o022):sys.exit(77)\n"
    " with os.fdopen(fd,'rb') as fh:\n"
    "  raw=fh.read()\n"
    "except OSError:\n"
    " sys.exit(77)\n"
    "if hashlib.sha256(raw).hexdigest()!=want:sys.exit(77)\n"
    "ns={'__name__':'fs_ops'}\n"
    "exec(compile(raw,'fs_ops.py','exec'),ns)\n"
    "c=[];g=0\n"
    "while g<n:\n"
    " p=sys.stdin.buffer.read(n-g)\n"
    " if not p:break\n"
    " c.append(p);g+=len(p)\n"
    "try:\n"
    " res=ns['dispatch_remote'](op,json.loads(b''.join(c)))\n"
    " sys.stdout.write(json.dumps(res))\n"
    "except ns['FsPathError'] as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(4)\n"
    "except FileNotFoundError as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(2)\n"
    "except ValueError as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(3)\n"
    "except Exception as e:\n"
    " sys.stderr.write(type(e).__name__+': '+str(e)+'\\n');sys.exit(1)\n"
)


def _prebaked_dir() -> str:
    return os.environ.get("CONCLAVE_SANDBOX_PREBAKED_DIR", "").strip()


def _sandbox_latch_key(handle: dict[str, Any]) -> str:
    for k in ("pod", "claim", "container", "id", "work"):
        v = handle.get(k)
        if v:
            return f"{k}:{v}"
    return ""


def _set_bounded_latch(store: dict[str, bool], key: str, value: bool, *, limit: int = _PREBAKED_LATCH_MAX) -> None:
    if not key:
        return
    if key not in store and len(store) >= limit:
        store.pop(next(iter(store)), None)
    store[key] = value


@functools.lru_cache(maxsize=1)
def _fs_ops_source() -> tuple[str, int, str]:
    raw = Path(__file__).with_name("fs_ops.py").read_bytes()
    return raw.decode("utf-8"), len(raw), hashlib.sha256(raw).hexdigest()


@dataclass
class ExecResult:
    exit_code: int
    stdout: str
    stderr: str
    timed_out: bool = False

    def clipped(self) -> dict:
        def clip(s: str) -> str:
            return s if len(s) <= MAX_OUTPUT else s[: MAX_OUTPUT // 2] + "\n...[clipped]...\n" + s[-MAX_OUTPUT // 2 :]

        return {"exit_code": self.exit_code, "stdout": clip(self.stdout), "stderr": clip(self.stderr), "timed_out": self.timed_out}


class _TooMuch(Exception):
    pass


async def collect(
    proc: asyncio.subprocess.Process, stdin: str | None, timeout: float, kill: Callable[[], None]
) -> tuple[bytes, bytes, str]:
    """``communicate`` with a limit on time and on how much is held. The last part says why it was cut: time, size or ""."""
    held = {proc.stdout: bytearray(), proc.stderr: bytearray()}

    async def feed() -> None:
        if stdin is None:
            return
        with contextlib.suppress(BrokenPipeError, ConnectionResetError):
            proc.stdin.write(stdin.encode())
            await proc.stdin.drain()
        proc.stdin.close()

    async def read(stream: asyncio.StreamReader) -> None:
        while chunk := await stream.read(65_536):
            held[stream] += chunk
            if len(held[stream]) > MAX_STREAM_BYTES:
                raise _TooMuch

    async def everything(*steps: Awaitable[Any], seconds: float) -> None:
        tasks = [asyncio.ensure_future(s) for s in steps]
        try:
            await asyncio.wait_for(asyncio.gather(*tasks), seconds)
        finally:
            for t in tasks:
                t.cancel()
            await asyncio.gather(*tasks, return_exceptions=True)

    async def discard(stream: asyncio.StreamReader) -> None:
        while await stream.read(65_536):
            pass

    async def stopped(reader: Callable[[asyncio.StreamReader], Awaitable[None]]) -> None:
        """Kill it and see it end. asyncio only calls a process ended once its pipes are read empty."""
        kill()
        with contextlib.suppress(_TooMuch, TimeoutError):
            await everything(reader(proc.stdout), reader(proc.stderr), proc.wait(), seconds=5)

    why = ""
    try:
        await everything(feed(), read(proc.stdout), read(proc.stderr), proc.wait(), seconds=timeout)
    except _TooMuch:
        why = "size"
        await stopped(discard)
    except TimeoutError:
        why = "time"
        await stopped(read)  # what it printed just before still counts
    except asyncio.CancelledError:
        kill()
        raise
    return bytes(held[proc.stdout]), bytes(held[proc.stderr]), why


class SandboxPathError(ValueError):
    pass


class ExecHandshakeError(RuntimeError):
    """Exec failed before the remote command started (e.g., pod exec WebSocket handshake rejected)."""


def safe_path(path: str) -> str:
    """A path inside /work. Absolute paths and ``..`` are refused before anything reaches the sandbox."""
    if not path or path.startswith("/") or "\x00" in path:
        raise SandboxPathError("use a path relative to the work folder")
    norm = posixpath.normpath(path)
    if norm == ".." or norm.startswith("../"):
        raise SandboxPathError("paths must stay inside the work folder")
    return norm


def safe_user_path(path: str) -> str:
    """A user-accessible path inside /work: refuses ``.conclave`` and its reserved internal files."""
    norm = safe_path(path)
    if norm == ".conclave" or norm.startswith(".conclave/"):
        raise SandboxPathError("paths inside .conclave are reserved")
    return norm


__all__ = [
    "BATCH_MAX_FILES",
    "JOB_CPU_SECONDS",
    "KEEP_BYTES",
    "KILLED",
    "MAX_EXPORT_BYTES",
    "MAX_OUTPUT",
    "MAX_STREAM_BYTES",
    "PART_BYTES",
    "SMALL_FILE_BYTES",
    "TOO_MUCH",
    "UNREADABLE_NAME",
    "WORKDIR",
    "Backend",
    "ExecHandshakeError",
    "ExecResult",
    "SandboxPathError",
    "collect",
    "readable_name",
    "safe_path",
    "safe_user_path",
]


class Backend(ABC):
    name: str
    #: More than this and the session's Python is stopped, before the machine's own limit takes everything down.
    memory_mb = int(os.environ.get("CONCLAVE_SANDBOX_PYTHON_MEMORY_MB", "1500"))

    @abstractmethod
    async def create(self, sandbox_id: str, template: str) -> dict:
        """Start a sandbox; return a handle (JSON) used for every later call."""

    @abstractmethod
    async def run(
        self, handle: dict, script: str, timeout: int, stdin: str | None = None, *,
        trusted: bool = False, cpu_seconds: int | None = None,
    ) -> ExecResult:  # fmt: skip
        """Run ``sh -c script`` in the work folder as the sandbox user, killed after ``timeout`` seconds.

        ``cpu_seconds`` is for commands that leave something running; by default the time limit covers it.

        ``trusted`` is only for our own supervisor and its client, never for anything a person or an agent wrote. In a
        container it changes nothing; the local backend runs them outside the profile that confines session code.
        """

    async def _run_fs_op_raw(
        self,
        handle: dict,
        op: str,
        args: dict[str, Any],
        *,
        timeout: int = 120,
        trusted: bool = False,
        cpu_seconds: int | None = None,
    ) -> ExecResult:
        """Execute one ``fs_ops.dispatch_remote`` operation isolated (``-I``) with exact-byte-length stdin.

        When ``CONCLAVE_SANDBOX_PREBAKED_DIR`` is explicitly configured, verifies ``st_uid == 0`` and hashes the
        actual ``fs_ops.py`` bytes before ``exec``-ing them (skipping the 31 KB stdin transfer) with per-sandbox
        latching and automatic fallback to stdin shipping.
        """
        src, src_bytes, src_sha = _fs_ops_source()
        payload = json.dumps(args, separators=(",", ":"))
        payload_bytes = len(payload.encode("utf-8"))
        prebaked_path = _prebaked_dir()
        latch_map: dict[str, bool] = getattr(self, "_prebaked_fs_latch", None)
        if latch_map is None:
            latch_map = {}
            self._prebaked_fs_latch = latch_map
        sbx_key = _sandbox_latch_key(handle)
        prebaked_ok = latch_map.get(sbx_key) if sbx_key else None
        try_prebaked = (
            bool(prebaked_path)
            and os.environ.get("CONCLAVE_SANDBOX_PREBAKED_DISABLE") != "1"
            and prebaked_ok is not False
        )
        if try_prebaked:
            pb_script = (
                f"{shlex.quote(self.python())} -I -c {shlex.quote(_FS_PREBAKED_BOOTSTRAP)} "
                f"{shlex.quote(prebaked_path)} {shlex.quote(src_sha)} {payload_bytes} {shlex.quote(op)}"
            )
            r = await self.run(
                handle, pb_script, timeout=timeout, stdin=payload, trusted=trusted, cpu_seconds=cpu_seconds
            )
            if r.exit_code != _PREBAKED_MISMATCH_EXIT:
                if prebaked_ok is None and r.exit_code == 0:
                    _set_bounded_latch(latch_map, sbx_key, True)
                return r
            # Pre-baked runtime absent, untrusted owner, or hash mismatch: fall back cleanly to stdin.
            _set_bounded_latch(latch_map, sbx_key, False)
        script = (
            f"{shlex.quote(self.python())} -I -c {shlex.quote(_FS_BOOTSTRAP)} "
            f"{src_bytes} {payload_bytes} {shlex.quote(op)}"
        )
        return await self.run(
            handle, script, timeout=timeout, stdin=src + payload, trusted=trusted, cpu_seconds=cpu_seconds
        )

    async def run_command(self, handle: dict, command: str, timeout: int) -> ExecResult:
        """Run a person's or an agent's shell command, keeping only the start and the end of what it prints."""
        args = " ".join(shlex.quote(a) for a in (_LIMITED, command, str(timeout), str(KEEP_BYTES)))
        # The command is stopped inside, in time to still say what it printed; the outer limit is a backstop.
        r = await self.run(handle, f"exec {shlex.quote(self.python())} -I -S -c {args}", timeout + 5)
        r.timed_out = r.timed_out or r.exit_code in KILLED
        return r

    @abstractmethod
    async def destroy(self, handle: dict) -> None:
        """Stop everything in the sandbox and delete it with its files. Fine to call twice."""

    @abstractmethod
    def handle_for(self, sandbox_id: str) -> dict:
        """Enough of a handle to destroy a sandbox whose creation never finished."""

    async def alive(self, handle: dict) -> bool:
        """Whether this sandbox (directory, container, or pod) is still alive and ready."""
        return True

    def owns(self, handle: dict) -> bool:
        """Whether this backend instance can reach and manage ``handle`` (always True for shared backends)."""
        return True

    async def write_workspace_mark(self, handle: dict, mark: str) -> None:
        """Write the per-sandbox workspace identity marker into ``/work/.conclave/workspace_mark`` (read-only)."""
        r = await self._run_fs_op_raw(handle, "write_mark", {"mark": mark}, timeout=30, trusted=True)
        if r.exit_code != 0:
            raise RuntimeError(f"failed to write workspace marker: {r.stderr.strip()[:300]}")

    async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
        """True iff the supervisor did not self-terminate (``ended`` absent) AND the workspace marker matches."""
        r = await self._run_fs_op_raw(
            handle,
            "check_mark",
            {"ctl": self.control_dir(handle), "expected": expected_mark or ""},
            timeout=15,
            trusted=True,
        )
        if r.timed_out:
            raise TimeoutError("workspace mark check timed out")
        if r.exit_code == 0:
            raw_out = r.stdout.strip()
            verdict: str | None = raw_out if raw_out in ("ok", "bad", "ended") else None
            if verdict is None and raw_out.startswith("{"):
                with contextlib.suppress(ValueError, AttributeError):
                    verdict = json.loads(raw_out).get("verdict")
            if verdict == "ok":
                return True
            if verdict in ("bad", "ended"):
                return False
        raise RuntimeError(f"workspace mark check indeterminate (exit {r.exit_code}): {r.stderr.strip()[:200]}")

    # Where the session's Python lives. See py_worker.

    def control_dir(self, handle: dict) -> str:
        return "/tmp/.conclave"

    def work_dir(self, handle: dict) -> str:
        return WORKDIR

    def python(self) -> str:
        return "python3"

    def runner_config(self, handle: dict) -> dict:
        """What the supervisor needs to know to start session code confined the way this backend confines it."""
        return {"memory_mb": self.memory_mb}

    async def list_sandboxes(self) -> list[tuple[str, dict]]:
        """Return ``(sandbox_id, handle)`` pairs currently present on the backend, for startup orphan sweep."""
        return []

    async def stop_processes(self, handle: dict) -> None:
        """Kill every session process in the sandbox, so that a new supervisor starts with nobody watching."""
        for _ in range(5):
            r = await self._run_fs_op_raw(handle, "stop_processes", {}, timeout=20, trusted=True)
            if r.exit_code == 0:
                with contextlib.suppress(ValueError):
                    if json.loads(r.stdout).get("left") == 0:
                        return
        raise RuntimeError("could not stop everything in the sandbox")

    # Shared recipes, built on _run_fs_op_raw(). All run isolated (-I) so files in /work can never shadow stdlib.

    async def _put_file_single(self, handle: dict, rel: str, data: bytes) -> None:
        r = await self._run_fs_op_raw(
            handle, "put_single", {"rel": rel, "b64": base64.b64encode(data).decode("ascii")}, timeout=120
        )
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise RuntimeError(f"write failed: {r.stderr.strip()[:300]}")

    async def _append_chunk(self, handle: dict, rel: str, chunk: bytes, *, err_prefix: str) -> None:
        r = await self._run_fs_op_raw(
            handle, "append_chunk", {"rel": rel, "b64": base64.b64encode(chunk).decode("ascii")}, timeout=120
        )
        if r.exit_code != 0:
            raise RuntimeError(f"{err_prefix}: {r.stderr.strip()[-300:]}")

    async def put_file(self, handle: dict, path: str, data: bytes) -> None:
        rel = safe_path(path)
        if len(data) <= PART_BYTES:
            await self._put_file_single(handle, rel, data)
            return
        tmp_name = f".conclave/.put-{uuid.uuid4().hex[:12]}"
        try:
            await self._put_file_single(handle, tmp_name, data[:PART_BYTES])
            for start in range(PART_BYTES, len(data), PART_BYTES):
                await self._append_chunk(
                    handle, tmp_name, data[start : start + PART_BYTES], err_prefix="write chunk failed"
                )
            r = await self._run_fs_op_raw(handle, "place_file", {"src": tmp_name, "rel": rel}, timeout=60)
            if r.exit_code == 4:
                raise SandboxPathError("paths must stay inside the work folder")
            if r.exit_code != 0:
                raise RuntimeError(f"write failed: {r.stderr.strip()[:300]}")
        except Exception:
            with contextlib.suppress(Exception):
                await self.run(handle, f"rm -f {shlex.quote(tmp_name)}", timeout=20)
            raise

    async def get_file(self, handle: dict, path: str, max_bytes: int = MAX_EXPORT_BYTES) -> bytes:
        rel = safe_path(path)
        r = await self._run_fs_op_raw(handle, "get_file", {"rel": rel, "limit": int(max_bytes)}, timeout=120)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip()[:300] or path)
        return base64.b64decode(json.loads(r.stdout)["b64"])

    async def list_files(self, handle: dict, path: str = ".") -> list[dict]:
        rel = safe_path(path)
        r = await self._run_fs_op_raw(handle, "list_files", {"rel": rel}, timeout=30)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip()[:300] or path)
        return list(json.loads(r.stdout)["files"])

    async def extract_tar(self, handle: dict, archive_path: str) -> ExecResult:
        """Safely extract a snapshot archive: refuse absolute paths, '..' segments, symlinks and device nodes."""
        rel = safe_path(archive_path)
        return await self._run_fs_op_raw(handle, "extract_tar", {"rel": rel}, timeout=120)

    async def pack(self, handle: dict, max_bytes: int, max_files: int = 5000) -> tuple[bytes, list[str], int]:
        """The work folder as one archive: (bytes, names left out because they didn't fit, files kept)."""
        r = await self._run_fs_op_raw(
            handle, "pack_tar", {"limit": int(max_bytes), "most": int(max_files)}, timeout=300
        )
        try:
            told = json.loads(r.stdout)
            size, kept, skipped = int(told["size"]), int(told["kept"]), [str(n)[:300] for n in told["skipped"]][:50]
        except (ValueError, KeyError, TypeError):
            raise RuntimeError(f"packing failed: {r.stderr.strip()[-300:]}") from None
        if size > max_bytes:
            raise RuntimeError("the work folder is too large to keep")
        data = b""
        while len(data) < size:
            part = await self._read_part(handle, ".conclave/session.tgz", len(data), PART_BYTES)
            if not part:
                break
            data += part
        await self.run(handle, "rm -f .conclave/session.tgz", timeout=20)
        if len(data) != size:
            raise RuntimeError("the work folder changed while it was being saved")
        return data, skipped, kept

    async def unpack(
        self, handle: dict, archive: bytes, *, on_progress: Callable[[], Awaitable[None]] | None = None
    ) -> None:
        """Put a saved work folder back into a clean sandbox, in parts, with the same checks as any other archive."""
        name = ".conclave/session.tgz"
        await self.put_file(handle, name, archive[:PART_BYTES])
        if on_progress is not None:
            await on_progress()
        for start in range(PART_BYTES, len(archive), PART_BYTES):
            await self._append_chunk(
                handle, name, archive[start : start + PART_BYTES], err_prefix="restore failed"
            )
            if on_progress is not None:
                await on_progress()
        r = await self.extract_tar(handle, name)
        if r.exit_code != 0:
            raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")

    async def _read_part(self, handle: dict, path: str, start: int, size: int) -> bytes:
        r = await self._run_fs_op_raw(
            handle, "read_part", {"rel": path, "start": int(start), "size": int(size)}, timeout=120
        )
        if r.exit_code != 0:
            raise RuntimeError(f"read failed: {r.stderr.strip()[-300:]}")
        return base64.b64decode(json.loads(r.stdout)["b64"])

    # Incremental workspace saving & restoring (remote recipes for Docker & Kubernetes; overridden in-process by LocalBackend).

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
        """Compare ``/work`` against ``known`` without following symlinks or opening non-regular files."""
        check_open = interim if check_open_write is None else bool(check_open_write)
        known_compact = {
            p: [int(m.get("bytes", -1)), int(m.get("mtime_ns", -1))]
            for p, m in (known or {}).items()
            if isinstance(m, dict)
        }
        r = await self._run_fs_op_raw(
            handle,
            "scan_work",
            {
                "known": known_compact,
                "max_files": int(max_files),
                "max_file_bytes": int(max_file_bytes),
                "interim": bool(interim),
                "check_open": bool(check_open),
                "own_paths": sorted(own_paths or ()),
                "settle_ns": int(max(0.0, settle_seconds) * 1_000_000_000),
                "expected_mark": str(expected_mark or ""),
                "control_dir": self.control_dir(handle),
            },
            timeout=120,
            trusted=True,
        )
        if r.exit_code != 0:
            raise RuntimeError(f"workspace scan failed: {r.stderr.strip()[-300:]}")
        raw = json.loads(r.stdout)
        return {
            "unchanged": {p: known[p] for p in raw.get("unchanged", []) if p in known},
            "changed": list(raw.get("changed", [])),
            "deleted": list(raw.get("deleted", [])),
            "unstable": list(raw.get("unstable", [])),
            "over_limit": [(str(p), str(reason)) for p, reason in raw.get("over_limit", [])],
            "workspace_lost": bool(raw.get("workspace_lost", False)),
        }

    async def hash_work_file(
        self, handle: dict, rel_path: str, *, expected_size: int, expected_mtime_ns: int, max_bytes: int
    ) -> dict | None:
        """Compute the authoritative SHA-256 of one regular file in ``/work`` (None if missing or changed)."""
        rel = safe_path(rel_path)
        r = await self._run_fs_op_raw(
            handle,
            "hash_file",
            {"rel": rel, "exp_sz": int(expected_size), "exp_mt": int(expected_mtime_ns), "limit": int(max_bytes)},
            timeout=120,
        )
        if r.exit_code != 0:
            raise RuntimeError(f"hash failed: {r.stderr.strip()[-300:]}")
        return json.loads(r.stdout)["result"]

    async def _read_part_checked(
        self, handle: dict, rel: str, offset: int, size: int, expected_size: int, expected_mtime_ns: int
    ) -> bytes | None:
        r = await self._run_fs_op_raw(
            handle,
            "read_part_checked",
            {
                "rel": rel,
                "off": int(offset),
                "sz": int(size),
                "exp_sz": int(expected_size),
                "exp_mt": int(expected_mtime_ns),
            },
            timeout=120,
        )
        if r.exit_code != 0:
            raise RuntimeError(f"read failed: {r.stderr.strip()[-300:]}")
        b64 = json.loads(r.stdout)["b64"]
        return None if b64 is None else base64.b64decode(b64)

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
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> bool:
        """Read ``rel_path`` out of the sandbox in chunks, verify server-side SHA-256, and stream to ``snapshots``."""
        rel = safe_path(rel_path)
        if expected_size > max_bytes:
            return False
        if expected_size <= PART_BYTES:
            chunk = await self._read_part_checked(handle, rel, 0, max(1, expected_size), expected_size, expected_mtime_ns)
            if chunk is None or len(chunk) != expected_size:
                return False
            if hashlib.sha256(chunk).hexdigest() != expected_sha:
                return False
            await snapshots.save(uri, space, chunk)
            if on_progress is not None:
                await on_progress()
            return True

        with tempfile.TemporaryFile() as tmp:
            h = hashlib.sha256()
            offset = 0
            while offset < expected_size:
                part = await self._read_part_checked(
                    handle, rel, offset, min(PART_BYTES, expected_size - offset), expected_size, expected_mtime_ns
                )
                if part is None or not part:
                    return False
                tmp.write(part)
                h.update(part)
                offset += len(part)
                if on_progress is not None:
                    await on_progress()
            if offset != expected_size or h.hexdigest() != expected_sha:
                return False
            tmp.flush()
            await snapshots.save_fd(uri, space, tmp.fileno(), expected_sha=expected_sha, max_bytes=max_bytes)
            if on_progress is not None:
                await on_progress()
            return True

    async def upload_work_files_batch(
        self,
        handle: dict,
        entries: list[dict],
        *,
        max_bytes: int,
        snapshots: SnapshotStore,
        space: str,
        on_progress: Callable[[], Awaitable[None]] | None = None,
        retry: Callable[[Callable[[], Awaitable[Any]]], Awaitable[Any]] | None = None,
    ) -> dict[str, tuple[str, str]]:
        """Pack small files out of the sandbox in size-limited gzipped tar batches over the exec channel."""
        if not entries:
            return {}
        results: dict[str, tuple[str, str]] = {}
        valid: list[dict] = []
        for entry in entries:
            sha = str(entry["sha256"])
            sz = int(entry["bytes"])
            if sz > max_bytes:
                results[sha] = ("unstable", "exceeds file size limit")
                continue
            rel = safe_user_path(str(entry["path"]))
            valid.append({**entry, "path": rel, "bytes": sz, "mtime_ns": int(entry["mtime_ns"]), "sha256": sha})

        batches: list[list[dict]] = []
        cur_batch: list[dict] = []
        cur_bytes = 0
        for item in valid:
            sz = int(item["bytes"])
            if cur_batch and (cur_bytes + sz > PART_BYTES or len(cur_batch) >= BATCH_MAX_FILES):
                batches.append(cur_batch)
                cur_batch = []
                cur_bytes = 0
            cur_batch.append(item)
            cur_bytes += sz
        if cur_batch:
            batches.append(cur_batch)

        upload_sem = asyncio.Semaphore(_S3_BATCH_CONCURRENCY)
        for batch in batches:
            r = await self._run_fs_op_raw(
                handle,
                "pack_batch",
                {"items": [{"path": e["path"], "bytes": e["bytes"], "mtime_ns": e["mtime_ns"]} for e in batch]},
                timeout=180,
                trusted=True,
            )
            if r.exit_code != 0:
                err_msg = f"batch read failed: {r.stderr.strip()[-300:]}"
                for item in batch:
                    results[item["sha256"]] = ("error", err_msg)
                continue

            by_path = {item["path"]: item for item in batch}
            verified: dict[str, bytes] = {}
            max_total = sum(int(item["bytes"]) for item in batch) + len(batch) * 1024 + 65_536
            seen_total = 0
            try:
                raw_tar = base64.b64decode(json.loads(r.stdout)["b64"])
                with tarfile.open(fileobj=io.BytesIO(raw_tar), mode="r:gz") as tf:
                    for member in tf:
                        if member.issym() or member.islnk() or member.isdev() or member.isfifo() or not member.isfile():
                            continue
                        try:
                            norm = safe_user_path(member.name)
                        except SandboxPathError:
                            continue
                        spec = by_path.get(norm)
                        if spec is None or norm in verified:
                            continue
                        exp_sz = int(spec["bytes"])
                        if member.size != exp_sz or seen_total + exp_sz > max_total:
                            continue
                        f = tf.extractfile(member)
                        if f is None:
                            continue
                        data = f.read(exp_sz + 1)
                        seen_total += len(data)
                        if len(data) != exp_sz or seen_total > max_total:
                            continue
                        if hashlib.sha256(data).hexdigest() != spec["sha256"]:
                            continue
                        verified[norm] = data
            except (ValueError, KeyError, tarfile.TarError, OSError) as exc:
                err_msg = f"batch unpack failed: {str(exc)[:200]}"
                for item in batch:
                    results[item["sha256"]] = ("error", err_msg)
                continue

            async def _upload_one(
                item: dict, data_map: dict[str, bytes] = verified
            ) -> tuple[str, tuple[str, str]]:
                sha = item["sha256"]
                data = data_map.get(item["path"])
                if data is None:
                    return sha, ("unstable", "file changed or failed integrity check")
                uri = str(item["uri"])
                async with upload_sem:
                    try:
                        if retry is not None:
                            await retry(lambda u=uri, b=data, sp=space: snapshots.save(u, sp, b))
                        else:
                            await snapshots.save(uri, space, data)
                        return sha, ("ok", "")
                    except Exception as exc:  # noqa: BLE001
                        return sha, ("error", str(exc)[:200] or type(exc).__name__)

            for sha, outcome in await asyncio.gather(*(_upload_one(item) for item in batch)):
                results[sha] = outcome
            if on_progress is not None:
                await on_progress()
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
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> None:
        """Restore one verified blob into ``/work/<rel_path>``, preserving ``mtime_ns`` and safe mode."""
        rel = safe_path(rel_path)
        if rel == ".conclave" or rel.startswith(".conclave/"):
            raise SandboxPathError("cannot restore into .conclave")
        safe_mode = (int(mode) & 0o700) | 0o600
        tmp_name = f".conclave/restore-{uuid.uuid4().hex[:12]}"
        try:
            with tempfile.TemporaryFile() as tmp:
                total = await snapshots.load_to_fd(uri, sha256, tmp.fileno())
                tmp.seek(0)
                first = tmp.read(PART_BYTES)
                await self.put_file(handle, tmp_name, first)
                if on_progress is not None:
                    await on_progress()
                written = len(first)
                while written < total:
                    chunk = tmp.read(PART_BYTES)
                    if not chunk:
                        break
                    await self._append_chunk(handle, tmp_name, chunk, err_prefix="restore chunk failed")
                    written += len(chunk)
                    if on_progress is not None:
                        await on_progress()

            r = await self._run_fs_op_raw(
                handle,
                "place_file",
                {"src": tmp_name, "rel": rel, "mt": int(mtime_ns), "mode": safe_mode},
                timeout=60,
            )
            if r.exit_code == 4:
                raise SandboxPathError("paths must stay inside the work folder")
            if r.exit_code != 0:
                raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")
        except Exception:
            with contextlib.suppress(Exception):
                await self.run(handle, f"rm -f {shlex.quote(tmp_name)}", timeout=20)
            raise
        if on_progress is not None:
            await on_progress()

    async def restore_work_files_batch(
        self,
        handle: dict,
        items: list[dict],
        *,
        snapshots: SnapshotStore,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> tuple[list[str], list[str]]:
        """Restore small verified blobs into ``/work`` in size-limited gzipped tar batches over the exec channel."""
        from ..snapshots import SnapshotMissing

        if not items:
            return [], []
        normalized = [{**item, "path": safe_user_path(str(item["path"]))} for item in items]

        batches: list[list[dict]] = []
        cur_batch: list[dict] = []
        cur_bytes = 0
        for item in normalized:
            sz = max(0, int(item.get("bytes") or 0))
            if cur_batch and (cur_bytes + sz > PART_BYTES or len(cur_batch) >= BATCH_MAX_FILES):
                batches.append(cur_batch)
                cur_batch = []
                cur_bytes = 0
            cur_batch.append(item)
            cur_bytes += sz
        if cur_batch:
            batches.append(cur_batch)

        restored: list[str] = []
        missing: list[str] = []
        load_sem = asyncio.Semaphore(_S3_BATCH_CONCURRENCY)
        for batch in batches:

            async def _load_one(item: dict) -> tuple[dict, bytes | None]:
                async with load_sem:
                    try:
                        data = await snapshots.load(str(item["uri"]), str(item["sha256"]))
                        return item, data
                    except SnapshotMissing:
                        return item, None

            loaded_batch = await asyncio.gather(*(_load_one(item) for item in batch))
            buf = io.BytesIO()
            meta: dict[str, list] = {}
            loaded_paths: list[str] = []
            with tarfile.open(fileobj=buf, mode="w:gz", compresslevel=1) as tf:
                for item, data in loaded_batch:
                    rel = item["path"]
                    sha = str(item["sha256"])
                    if data is None:
                        missing.append(rel)
                        continue
                    safe_mode = (int(item.get("mode") or 0o644) & 0o700) | 0o600
                    ti = tarfile.TarInfo(name=rel)
                    ti.type = tarfile.REGTYPE
                    ti.size = len(data)
                    ti.mode = safe_mode
                    tf.addfile(ti, io.BytesIO(data))
                    meta[rel] = [sha, int(item.get("mtime_ns") or 0), safe_mode]
                    loaded_paths.append(rel)
            if not loaded_paths:
                if on_progress is not None:
                    await on_progress()
                continue
            r = await self._run_fs_op_raw(
                handle,
                "unpack_batch",
                {"meta": meta, "tar": base64.b64encode(buf.getvalue()).decode("ascii")},
                timeout=180,
                trusted=True,
            )
            if r.exit_code == 4:
                raise SandboxPathError("paths must stay inside the work folder")
            if r.exit_code != 0:
                raise RuntimeError(f"batch restore failed: {r.stderr.strip()[-300:]}")
            restored.extend(loaded_paths)
            if on_progress is not None:
                await on_progress()
        return restored, missing

    # Background commands. Each holds a lock on its own file for as long as it lives.

    async def start_job(self, handle: dict, job_id: str, command: str) -> None:
        r = await self._run_fs_op_raw(
            handle,
            "start_job",
            {"job": f".conclave/jobs/{job_id}", "command": command},
            timeout=30,
            cpu_seconds=JOB_CPU_SECONDS,
        )
        if r.exit_code != 0:
            raise RuntimeError(r.stderr.strip()[:300])

    async def _jobs(self, handle: dict, job_id: str = "") -> list[dict]:
        r = await self._run_fs_op_raw(handle, "list_jobs", {"only": job_id, "most": MAX_OUTPUT}, timeout=30)
        try:
            return list(json.loads(r.stdout)["jobs"]) if r.exit_code == 0 else []
        except (ValueError, KeyError):
            return []

    async def job_status(self, handle: dict, job_id: str) -> dict:
        found = await self._jobs(handle, job_id)
        if not found:
            raise FileNotFoundError("unknown job")
        return found[0]

    async def jobs_running(self, handle: dict) -> bool:
        """Whether a command started in the background is still going."""
        return any(j.get("state") == "running" for j in await self._jobs(handle))
