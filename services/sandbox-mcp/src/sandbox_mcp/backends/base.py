"""What every sandbox backend provides, and the shell recipes they share.

Backends only need to create, run a command, and destroy. Files move through the command channel as base64,
so the same recipes work over a local subprocess, ``docker exec`` and the Kubernetes exec API, and binary
content never depends on a transport's stdin handling.
"""

from __future__ import annotations

import asyncio
import base64
import contextlib
import hashlib
import io
import json
import os
import posixpath
import shlex
import tarfile
import tempfile
import textwrap
import uuid
from abc import ABC, abstractmethod
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any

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


UNREADABLE_NAME = "its name isn't readable text; rename it to have it saved"


def readable_name(name: str) -> str | None:
    """How to show a file name that isn't valid text (from an old zip, say), or None when the name is fine as it is."""
    shown = os.fsencode(name).decode("utf-8", "replace")
    return None if shown == name else shown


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
        py = textwrap.dedent("""\
            import os, stat, sys
            mark = sys.argv[1]
            flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
            root = os.open('.', flags)
            cdir = -1
            fd = -1
            try:
                try:
                    os.mkdir('.conclave', 0o755, dir_fd=root)
                except FileExistsError:
                    pass
                cdir = os.open('.conclave', flags, dir_fd=root)
                try:
                    st = os.lstat('workspace_mark', dir_fd=cdir)
                    if stat.S_ISLNK(st.st_mode):
                        os.unlink('workspace_mark', dir_fd=cdir)
                    else:
                        os.chmod('workspace_mark', 0o600, dir_fd=cdir)
                except FileNotFoundError:
                    pass
                tmp = '.workspace_mark.tmp'
                try:
                    os.unlink(tmp, dir_fd=cdir)
                except FileNotFoundError:
                    pass
                fd = os.open(tmp, os.O_CREAT | os.O_EXCL | os.O_WRONLY | os.O_NOFOLLOW, 0o600, dir_fd=cdir)
                os.write(fd, (mark + '\\n').encode('ascii'))
                os.fchmod(fd, 0o444)
                os.close(fd)
                fd = -1
                os.replace(tmp, 'workspace_mark', src_dir_fd=cdir, dst_dir_fd=cdir)
            finally:
                if fd >= 0:
                    os.close(fd)
                if cdir >= 0:
                    os.close(cdir)
                os.close(root)
        """)
        r = await self.run(
            handle, f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(mark)}", timeout=30, trusted=True
        )
        if r.exit_code != 0:
            raise RuntimeError(f"failed to write workspace marker: {r.stderr.strip()[:300]}")

    async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
        """True iff the supervisor did not self-terminate (``ended`` absent) AND the workspace marker matches."""
        ctl = self.control_dir(handle)
        py = textwrap.dedent("""\
            import hmac, os, stat, sys
            ctl, expected = sys.argv[1], sys.argv[2]
            if ctl and os.path.exists(os.path.join(ctl, 'ended')):
                print('ended')
                sys.exit(0)
            if not expected:
                print('ok')
                sys.exit(0)
            flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
            root = cdir = fd = -1
            try:
                root = os.open('.', flags)
                cdir = os.open('.conclave', flags, dir_fd=root)
                fd = os.open('workspace_mark', os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cdir)
                st = os.fstat(fd)
                if not stat.S_ISREG(st.st_mode) or st.st_size > 256:
                    print('bad')
                    sys.exit(0)
                actual = os.read(fd, 256).decode('utf-8', 'replace').strip()
                print('ok' if hmac.compare_digest(actual, expected) else 'bad')
            except OSError:
                print('bad')
            finally:
                for f in (fd, cdir, root):
                    if f >= 0:
                        try:
                            os.close(f)
                        except OSError:
                            pass
        """)
        r = await self.run(
            handle,
            f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(ctl)} {shlex.quote(expected_mark or '')}",
            timeout=15,
            trusted=True,
        )
        if r.timed_out:
            raise TimeoutError("workspace mark check timed out")
        if r.exit_code == 0:
            verdict = r.stdout.strip()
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
        # Preserve PID 1 (and under Docker `--init`, its single keepalive `sleep infinity` child) plus our own session.
        sweep = textwrap.dedent("""\
            import os, signal
            mine = os.getsid(0)
            def read_stat(pid):
                with open(f'/proc/{pid}/stat', 'rb') as f:
                    rest = f.read().rpartition(b')')[2].split()
                return rest[0], int(rest[1]), int(rest[3])
            keep = {1}
            try:
                with open('/proc/1/comm', 'rb') as f:
                    init_comm = f.read().strip()
            except OSError:
                init_comm = b''
            if init_comm != b'sleep':
                for pid in sorted(int(n) for n in os.listdir('/proc') if n.isdigit() and n != '1'):
                    try:
                        _, ppid, _ = read_stat(pid)
                        if ppid == 1 and open(f'/proc/{pid}/cmdline', 'rb').read() == b'sleep\\x00infinity\\x00':
                            keep.add(pid)
                            break
                    except OSError:
                        continue
            for name in os.listdir('/proc'):
                if not name.isdigit():
                    continue
                pid = int(name)
                if pid in keep:
                    continue
                try:
                    state, _, sid = read_stat(pid)
                except OSError:
                    continue
                if state != b'Z' and sid != mine:
                    try:
                        os.kill(pid, signal.SIGKILL)
                    except OSError:
                        pass
            left = 0
            for name in os.listdir('/proc'):
                if not name.isdigit():
                    continue
                pid = int(name)
                if pid in keep:
                    continue
                try:
                    state, _, sid = read_stat(pid)
                except OSError:
                    continue
                left += state != b'Z' and sid != mine
            print(left)
        """)
        for _ in range(5):
            r = await self.run(handle, f"{shlex.quote(self.python())} -I -S -c {shlex.quote(sweep)}", timeout=20, trusted=True)
            if r.exit_code == 0 and r.stdout.strip() == "0":
                return
        raise RuntimeError("could not stop everything in the sandbox")

    # Shared recipes, built on run(). All run isolated (-I) so files in /work can never shadow stdlib.

    async def _put_file_single(self, handle: dict, rel: str, data: bytes) -> None:
        encoded = base64.b64encode(data).decode()
        # Refuse symlinks escaping the work folder BEFORE creating any directory, and read exact stdin bytes.
        py = textwrap.dedent("""\
            import base64, os, sys
            root = os.path.realpath('.')
            rel = sys.argv[1]
            parts = [p for p in rel.split('/') if p and p != '.']
            cur = root
            for part in parts[:-1]:
                cur = os.path.join(cur, part)
                if os.path.islink(cur):
                    sys.stderr.write('escapes work folder\\n'); sys.exit(4)
                if os.path.exists(cur):
                    rp = os.path.realpath(cur)
                    if not (rp == root or rp.startswith(root + os.sep)):
                        sys.stderr.write('escapes work folder\\n'); sys.exit(4)
            dest = os.path.abspath(os.path.join(root, rel))
            parent = os.path.dirname(dest)
            os.makedirs(parent, exist_ok=True)
            rp = os.path.realpath(parent)
            if not (rp == root or rp.startswith(root + os.sep)):
                sys.stderr.write('escapes work folder\\n'); sys.exit(4)
            if os.path.islink(dest):
                sys.stderr.write('refusing symlink\\n'); sys.exit(4)
            n = int(sys.argv[2]); chunks = []; got = 0
            while got < n:
                part = sys.stdin.buffer.read(n - got)
                if not part: break
                chunks.append(part); got += len(part)
            with open(dest, 'wb') as f:
                f.write(base64.b64decode(b''.join(chunks)))
        """)
        script = f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(rel)} {len(encoded)}"
        r = await self.run(handle, script, timeout=120, stdin=encoded)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise RuntimeError(f"write failed: {r.stderr.strip()[:300]}")

    async def put_file(self, handle: dict, path: str, data: bytes) -> None:
        rel = safe_path(path)
        if len(data) <= PART_BYTES:
            await self._put_file_single(handle, rel, data)
            return
        tmp_name = f".conclave/.put-{uuid.uuid4().hex[:12]}"
        append_py = (
            "import base64,sys;n=int(sys.argv[2]);c=[];g=0\n"
            "while g<n:\n"
            " p=sys.stdin.buffer.read(n-g)\n"
            " if not p:break\n"
            " c.append(p);g+=len(p)\n"
            "open(sys.argv[1],'ab').write(base64.b64decode(b''.join(c)))"
        )
        place_py = textwrap.dedent("""\
            import os, stat, sys
            src, rel = sys.argv[1], sys.argv[2]
            parts = [p for p in rel.split('/') if p and p != '.']
            cur = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
            try:
                for p in parts[:-1]:
                    try:
                        os.mkdir(p, 0o755, dir_fd=cur)
                    except FileExistsError:
                        pass
                    nxt = os.open(p, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                    os.close(cur); cur = nxt
                leaf = parts[-1]
                try:
                    if stat.S_ISLNK(os.lstat(leaf, dir_fd=cur).st_mode):
                        sys.exit(4)
                except FileNotFoundError:
                    pass
                os.replace(src, leaf, dst_dir_fd=cur)
            except OSError as exc:
                sys.stderr.write(str(exc) + '\\n')
                sys.exit(4 if exc.errno == 40 else 1)
            finally:
                os.close(cur)
        """)
        try:
            await self._put_file_single(handle, tmp_name, data[:PART_BYTES])
            for start in range(PART_BYTES, len(data), PART_BYTES):
                encoded = base64.b64encode(data[start : start + PART_BYTES]).decode()
                r = await self.run(
                    handle,
                    f"{shlex.quote(self.python())} -I -c {shlex.quote(append_py)} {shlex.quote(tmp_name)} {len(encoded)}",
                    timeout=120,
                    stdin=encoded,
                )
                if r.exit_code != 0:
                    raise RuntimeError(f"write chunk failed: {r.stderr.strip()[:300]}")
            r = await self.run(
                handle,
                f"{shlex.quote(self.python())} -I -c {shlex.quote(place_py)} {shlex.quote(tmp_name)} {shlex.quote(rel)}",
                timeout=60,
            )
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
        py = textwrap.dedent("""\
            import base64, os, sys
            root = os.path.realpath('.')
            cand = os.path.join(root, sys.argv[1])
            limit = int(sys.argv[2])
            if os.path.islink(cand):
                sys.stderr.write('escapes work folder\\n'); sys.exit(4)
            if not os.path.isfile(cand):
                sys.stderr.write('not a file\\n'); sys.exit(2)
            rp = os.path.realpath(cand)
            if not (rp == root or rp.startswith(root + os.sep)):
                sys.stderr.write('escapes work folder\\n'); sys.exit(4)
            if os.path.getsize(rp) > limit:
                sys.stderr.write('file too large\\n'); sys.exit(3)
            with open(rp, 'rb') as f:
                sys.stdout.write(base64.b64encode(f.read()).decode())
        """)
        script = f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(rel)} {int(max_bytes)}"
        r = await self.run(handle, script, timeout=120)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip()[:300] or path)
        return base64.b64decode(r.stdout)

    async def list_files(self, handle: dict, path: str = ".") -> list[dict]:
        rel = safe_path(path)
        py = textwrap.dedent("""\
            import os, sys
            root = os.path.realpath('.')
            base = os.path.join(root, sys.argv[1])
            if os.path.islink(base):
                sys.stderr.write('escapes work folder\\n'); sys.exit(4)
            rp = os.path.realpath(base)
            if not (rp == root or rp.startswith(root + os.sep)):
                sys.stderr.write('escapes work folder\\n'); sys.exit(4)
            if not os.path.isdir(rp):
                sys.stderr.write('not a directory\\n'); sys.exit(2)
            def shown(p):
                text = os.fsencode(p).decode('utf-8', 'replace')
                return ''.join(c if ord(c) > 31 and ord(c) != 127 else '\\ufffd' for c in text)
            out = []
            for dirpath, dirnames, filenames in os.walk(rp, followlinks=False):
                rel_dir = os.path.relpath(dirpath, rp)
                depth = 0 if rel_dir == '.' else rel_dir.count(os.sep) + 1
                dirnames[:] = sorted(
                    d for d in dirnames
                    if not (rel_dir == '.' and d == '.conclave')
                    and not os.path.islink(os.path.join(dirpath, d))
                    and depth < 3
                )
                for d in dirnames:
                    p = d if rel_dir == '.' else rel_dir + '/' + d
                    out.append(f'd\\t0\\t{shown(p)}')
                for f in sorted(filenames):
                    fp = os.path.join(dirpath, f)
                    if os.path.islink(fp):
                        continue
                    p = f if rel_dir == '.' else rel_dir + '/' + f
                    try:
                        size = os.path.getsize(fp)
                    except OSError:
                        continue
                    out.append(f'f\\t{size}\\t{shown(p)}')
            print('\\n'.join(out[:500]))
        """)
        script = f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(rel)}"
        r = await self.run(handle, script, timeout=30)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip()[:300] or path)
        out = []
        for line in r.stdout.split("\n"):
            if not line.strip():
                continue
            kind, size, name = line.split("\t", 2)
            out.append({"path": name, "type": "dir" if kind == "d" else "file", "bytes": int(size)})
        return out

    async def extract_tar(self, handle: dict, archive_path: str) -> ExecResult:
        """Safely extract a snapshot archive: refuse absolute paths, '..' segments, symlinks and device nodes."""
        rel = safe_path(archive_path)
        py = textwrap.dedent("""\
            import os, sys, tarfile
            root = os.path.realpath('.')
            arch = os.path.join(root, sys.argv[1])
            with tarfile.open(arch, 'r:gz') as tf:
                members = tf.getmembers()
                for m in members:
                    if m.issym() or m.islnk() or m.isdev():
                        raise ValueError('unsafe tar member')
                    norm = os.path.normpath(m.name)
                    if (
                        os.path.isabs(m.name)
                        or norm == '..'
                        or norm.startswith('..' + os.sep)
                        or norm == '.conclave'
                        or norm.startswith('.conclave' + os.sep)
                    ):
                        raise ValueError('unsafe tar path')
                    dest = os.path.realpath(os.path.join(root, norm))
                    if not (dest == root or dest.startswith(root + os.sep)):
                        raise ValueError('unsafe tar path')
                tf.extractall(root, members=members)
            os.remove(arch)
        """)
        return await self.run(handle, f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(rel)}", timeout=120)

    async def pack(self, handle: dict, max_bytes: int, max_files: int = 5000) -> tuple[bytes, list[str], int]:
        """The work folder as one archive: (bytes, names left out because they didn't fit, files kept).

        Links and anything that isn't a plain file stay behind. Small files go first, so one huge file can't push out
        the rest.
        """
        py = textwrap.dedent("""\
            import json, os, sys, tarfile
            limit, most = int(sys.argv[1]), int(sys.argv[2])
            found, skipped = [], []
            for folder, names, files in os.walk('.', followlinks=False):
                if folder == '.':
                    names[:] = [n for n in names if n != '.conclave']
                names[:] = [n for n in names if n != '__pycache__' and not os.path.islink(os.path.join(folder, n))]
                for n in files:
                    path = os.path.join(folder, n)
                    if os.path.isfile(path) and not os.path.islink(path):
                        found.append((os.path.getsize(path), path))
            os.makedirs('.conclave', exist_ok=True)
            out, room, kept = '.conclave/session.tgz', limit * 4, 0
            with tarfile.open(out, 'w:gz', compresslevel=3) as tar:
                for size, path in sorted(found):
                    if kept >= most or size > room or os.path.getsize(out) + size // 20 > limit:
                        skipped.append(path[2:])
                        continue
                    tar.add(path, recursive=False)
                    room -= size
                    kept += 1
            print(json.dumps({'size': os.path.getsize(out), 'skipped': skipped[:50], 'kept': kept}))
        """)
        r = await self.run(handle, f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {int(max_bytes)} {int(max_files)}", timeout=300)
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
            part = base64.b64encode(archive[start : start + PART_BYTES]).decode()
            py = (
                "import base64,sys;n=int(sys.argv[2]);c=[];g=0\n"
                "while g<n:\n"
                " p=sys.stdin.buffer.read(n-g)\n"
                " if not p:break\n"
                " c.append(p);g+=len(p)\n"
                "open(sys.argv[1],'ab').write(base64.b64decode(b''.join(c)))"
            )
            r = await self.run(
                handle, f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {name} {len(part)}", timeout=120, stdin=part
            )
            if r.exit_code != 0:
                raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")
            if on_progress is not None:
                await on_progress()
        r = await self.extract_tar(handle, name)
        if r.exit_code != 0:
            raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")

    async def _read_part(self, handle: dict, path: str, start: int, size: int) -> bytes:
        py = (
            "import base64,os,sys;f=os.open(sys.argv[1],os.O_RDONLY|os.O_NOFOLLOW);os.lseek(f,int(sys.argv[2]),0)\n"
            "sys.stdout.write(base64.b64encode(os.read(f,int(sys.argv[3]))).decode())"
        )
        r = await self.run(
            handle, f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(path)} {start} {size}", timeout=120
        )
        if r.exit_code != 0:
            raise RuntimeError(f"read failed: {r.stderr.strip()[-300:]}")
        return base64.b64decode(r.stdout)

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
        """Compare ``/work`` against ``known`` without following symlinks or opening non-regular files.

        Returns ``{"unchanged", "changed", "deleted", "unstable", "over_limit", "workspace_lost"}``.
        """
        check_open = interim if check_open_write is None else bool(check_open_write)
        known_compact = {
            p: [int(m.get("bytes", -1)), int(m.get("mtime_ns", -1))]
            for p, m in (known or {}).items()
            if isinstance(m, dict)
        }
        payload = json.dumps(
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
                "unreadable": UNREADABLE_NAME,
            }
        )
        payload_len = len(payload.encode("utf-8"))
        py = textwrap.dedent("""\
            import hashlib, hmac, json, os, stat, sys, time
            n = int(sys.argv[1]); chunks = []; got = 0
            while got < n:
                part = sys.stdin.buffer.read(n - got)
                if not part: break
                chunks.append(part); got += len(part)
            cfg = json.loads(b''.join(chunks).decode('utf-8'))
            known = cfg['known']
            max_files = cfg['max_files']
            max_file_bytes = cfg['max_file_bytes']
            interim = cfg['interim']
            check_open = cfg['check_open']
            own_paths = set(cfg.get('own_paths') or ())
            settle_ns = cfg['settle_ns']
            expected_mark = str(cfg.get('expected_mark') or '')
            control_dir = str(cfg.get('control_dir') or '')
            now_ns = time.time_ns()

            def mark_valid():
                if control_dir and os.path.exists(os.path.join(control_dir, 'ended')):
                    return False
                if not expected_mark:
                    return True
                r_fd = c_fd = f_fd = -1
                try:
                    fl = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
                    r_fd = os.open('.', fl)
                    c_fd = os.open('.conclave', fl, dir_fd=r_fd)
                    f_fd = os.open('workspace_mark', os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=c_fd)
                    st = os.fstat(f_fd)
                    if not stat.S_ISREG(st.st_mode) or st.st_size > 256:
                        return False
                    val = os.read(f_fd, 256).decode('utf-8', 'replace').strip()
                    return hmac.compare_digest(val, expected_mark)
                except OSError:
                    return False
                finally:
                    for x in (f_fd, c_fd, r_fd):
                        if x >= 0:
                            try:
                                os.close(x)
                            except OSError:
                                pass

            if not mark_valid():
                print(json.dumps({
                    'unchanged': [], 'changed': [], 'deleted': [],
                    'unstable': [], 'over_limit': [], 'workspace_lost': True,
                }))
                sys.exit(0)

            open_write = set()
            if check_open and os.path.isdir('/proc'):
                me = os.getpid()
                for name in os.listdir('/proc'):
                    if not name.isdigit() or int(name) == me:
                        continue
                    fd_dir = f'/proc/{name}/fd'
                    info_dir = f'/proc/{name}/fdinfo'
                    try:
                        fds = os.listdir(fd_dir)
                    except OSError:
                        continue
                    for fd in fds:
                        try:
                            with open(f'{info_dir}/{fd}', 'r', errors='ignore') as f:
                                flags = 0
                                for line in f:
                                    if line.startswith('flags:'):
                                        flags = int(line.split()[1], 8)
                                        break
                            if (flags & 3) != 0:
                                st = os.stat(f'{fd_dir}/{fd}')
                                if stat.S_ISREG(st.st_mode):
                                    open_write.add((st.st_dev, st.st_ino))
                        except (OSError, ValueError):
                            continue

            seen = []
            hard_cap = max(max_files * 4, 20000)

            def walk(dfd, prefix):
                if len(seen) >= hard_cap:
                    return
                try:
                    entries = list(os.scandir(dfd))
                except OSError:
                    return
                entries.sort(key=lambda e: e.name)
                for e in entries:
                    if len(seen) >= hard_cap:
                        break
                    name = e.name
                    if (not prefix and name == '.conclave') or name == '__pycache__':
                        continue
                    shown = os.fsencode(name).decode('utf-8', 'replace')
                    if shown != name:
                        over_limit.append([f'{prefix}/{shown}' if prefix else shown, unreadable])
                        continue
                    try:
                        st = os.lstat(name, dir_fd=dfd)
                    except OSError:
                        continue
                    rel = f'{prefix}/{name}' if prefix else name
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

            over_limit = []
            unreadable = cfg['unreadable']
            root_fd = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
            try:
                walk(root_fd, '')
            finally:
                os.close(root_fd)

            if len(seen) > max_files:
                seen.sort(key=lambda x: (x[1], x[0]))
                for rel, *_ in seen[max_files:]:
                    over_limit.append([rel, 'exceeds file count limit'])
                seen = seen[:max_files]
            seen.sort(key=lambda x: x[0])

            unchanged = []
            changed = []
            unstable = []
            seen_paths = set()

            def open_rel(rel):
                parts = rel.split('/')
                cur = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
                try:
                    for part in parts[:-1]:
                        nxt = os.open(part, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                        os.close(cur)
                        cur = nxt
                    fd = os.open(parts[-1], os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cur)
                    return fd, cur
                except Exception:
                    os.close(cur)
                    raise

            for rel, size, mtime_ns, mode, dev, ino in seen:
                seen_paths.add(rel)
                if check_open and (dev, ino) in open_write:
                    unstable.append(rel)
                    continue
                prev = known.get(rel)
                if prev is not None and prev[0] == size and prev[1] == mtime_ns:
                    unchanged.append(rel)
                    continue
                if (interim or (check_open and rel not in own_paths)) and (now_ns - mtime_ns) < settle_ns:
                    unstable.append(rel)
                    continue
                if size > max_file_bytes:
                    over_limit.append([rel, f'exceeds {max_file_bytes // 1_000_000} MB file size limit'])
                    continue
                try:
                    fd, parent_fd = open_rel(rel)
                except OSError:
                    unstable.append(rel)
                    continue
                try:
                    st1 = os.fstat(fd)
                    if not stat.S_ISREG(st1.st_mode) or st1.st_size != size or st1.st_mtime_ns != mtime_ns:
                        unstable.append(rel)
                        continue
                    h = hashlib.sha256()
                    total = 0
                    while True:
                        chunk = os.read(fd, 1024 * 1024)
                        if not chunk:
                            break
                        total += len(chunk)
                        if total > max_file_bytes:
                            break
                        h.update(chunk)
                    st2 = os.fstat(fd)
                    st_l = os.lstat(rel.rsplit('/', 1)[-1], dir_fd=parent_fd)
                    if (
                        total != size
                        or st2.st_size != size
                        or st2.st_mtime_ns != mtime_ns
                        or st2.st_ino != ino
                        or st_l.st_ino != ino
                    ):
                        unstable.append(rel)
                        continue
                    changed.append({
                        'path': rel, 'bytes': size, 'mtime_ns': mtime_ns, 'mode': mode, 'sha256': h.hexdigest()
                    })
                except OSError:
                    unstable.append(rel)
                finally:
                    os.close(fd)
                    os.close(parent_fd)

            if not mark_valid():
                print(json.dumps({
                    'unchanged': [], 'changed': [], 'deleted': [],
                    'unstable': [], 'over_limit': [], 'workspace_lost': True,
                }))
                sys.exit(0)
            deleted = sorted(p for p in known if p not in seen_paths)
            print(json.dumps({
                'unchanged': unchanged, 'changed': changed, 'deleted': deleted,
                'unstable': unstable, 'over_limit': over_limit, 'workspace_lost': False,
            }))
        """)
        r = await self.run(
            handle, f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {payload_len}", timeout=120, stdin=payload, trusted=True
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
        py = textwrap.dedent("""\
            import hashlib, json, os, stat, sys
            rel, exp_sz, exp_mt, limit = sys.argv[1], int(sys.argv[2]), int(sys.argv[3]), int(sys.argv[4])
            parts = rel.split('/')
            cur = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
            fd = None
            try:
                for p in parts[:-1]:
                    nxt = os.open(p, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                    os.close(cur); cur = nxt
                fd = os.open(parts[-1], os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cur)
                st1 = os.fstat(fd)
                if not stat.S_ISREG(st1.st_mode) or st1.st_size != exp_sz or st1.st_mtime_ns != exp_mt or st1.st_size > limit:
                    sys.exit(5)
                h = hashlib.sha256(); total = 0
                while True:
                    c = os.read(fd, 1024 * 1024)
                    if not c: break
                    total += len(c)
                    if total > limit: sys.exit(5)
                    h.update(c)
                st2 = os.fstat(fd); stl = os.lstat(parts[-1], dir_fd=cur)
                if total != exp_sz or st2.st_size != exp_sz or st2.st_mtime_ns != exp_mt or stl.st_ino != st1.st_ino:
                    sys.exit(5)
                print(json.dumps({'sha256': h.hexdigest(), 'bytes': exp_sz, 'mtime_ns': exp_mt, 'mode': st1.st_mode & 0o777}))
            except OSError:
                sys.exit(5)
            finally:
                if fd is not None: os.close(fd)
                os.close(cur)
        """)
        r = await self.run(
            handle,
            f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(rel)} {int(expected_size)} {int(expected_mtime_ns)} {int(max_bytes)}",
            timeout=120,
        )
        if r.exit_code == 5:
            return None
        if r.exit_code != 0:
            raise RuntimeError(f"hash failed: {r.stderr.strip()[-300:]}")
        return json.loads(r.stdout)

    async def _read_part_checked(
        self, handle: dict, rel: str, offset: int, size: int, expected_size: int, expected_mtime_ns: int
    ) -> bytes | None:
        py = textwrap.dedent("""\
            import base64, os, stat, sys
            rel, off, sz, exp_sz, exp_mt = sys.argv[1], int(sys.argv[2]), int(sys.argv[3]), int(sys.argv[4]), int(sys.argv[5])
            parts = rel.split('/')
            cur = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
            fd = None
            try:
                for p in parts[:-1]:
                    nxt = os.open(p, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                    os.close(cur); cur = nxt
                fd = os.open(parts[-1], os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cur)
                st1 = os.fstat(fd)
                if not stat.S_ISREG(st1.st_mode) or st1.st_size != exp_sz or st1.st_mtime_ns != exp_mt:
                    sys.exit(5)
                os.lseek(fd, off, 0)
                chunk = os.read(fd, sz)
                st2 = os.fstat(fd); stl = os.lstat(parts[-1], dir_fd=cur)
                if st2.st_size != exp_sz or st2.st_mtime_ns != exp_mt or stl.st_ino != st1.st_ino:
                    sys.exit(5)
                sys.stdout.write(base64.b64encode(chunk).decode())
            except OSError:
                sys.exit(5)
            finally:
                if fd is not None: os.close(fd)
                os.close(cur)
        """)
        r = await self.run(
            handle,
            f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(rel)} {int(offset)} {int(size)} {int(expected_size)} {int(expected_mtime_ns)}",
            timeout=120,
        )
        if r.exit_code == 5:
            return None
        if r.exit_code != 0:
            raise RuntimeError(f"read failed: {r.stderr.strip()[-300:]}")
        return base64.b64decode(r.stdout)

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
        """Read ``rel_path`` out of the sandbox in chunks, verify server-side SHA-256, and stream to ``snapshots``.

        Returns ``False`` if the file vanished or changed mid-read; raises on storage failures.
        """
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
        """Pack small files out of the sandbox in size-limited gzipped tar batches over the exec channel.

        Each arrived file's path, type (regular file only, no links), byte count, and SHA-256 are verified on the
        server before saving to ``snapshots``. Returns ``{sha256: ("ok"|"unstable"|"error", detail)}``.
        """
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

        pack_py = textwrap.dedent("""\
            import base64, io, json, os, stat, sys, tarfile
            n = int(sys.argv[1]); chunks = []; got = 0
            while got < n:
                p = sys.stdin.buffer.read(n - got)
                if not p: break
                chunks.append(p); got += len(p)
            items = json.loads(b''.join(chunks).decode('utf-8'))
            buf = io.BytesIO()
            with tarfile.open(fileobj=buf, mode='w:gz', compresslevel=1) as tf:
                for it in items:
                    rel = it['path']; exp_sz = int(it['bytes']); exp_mt = int(it['mtime_ns'])
                    parts = [p for p in rel.split('/') if p and p != '.']
                    if not parts or parts[0] == '.conclave':
                        continue
                    cur = -1; fd = -1
                    try:
                        cur = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
                        for p in parts[:-1]:
                            nxt = os.open(p, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                            os.close(cur); cur = nxt
                        fd = os.open(parts[-1], os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cur)
                        st1 = os.fstat(fd)
                        if not stat.S_ISREG(st1.st_mode) or st1.st_size != exp_sz or st1.st_mtime_ns != exp_mt:
                            continue
                        data = bytearray()
                        while len(data) <= exp_sz:
                            part = os.read(fd, max(65536, exp_sz - len(data) + 1))
                            if not part: break
                            data.extend(part)
                        if len(data) != exp_sz:
                            continue
                        st2 = os.fstat(fd); stl = os.lstat(parts[-1], dir_fd=cur)
                        if st2.st_size != exp_sz or st2.st_mtime_ns != exp_mt or stl.st_ino != st1.st_ino:
                            continue
                        ti = tarfile.TarInfo(name=rel)
                        ti.type = tarfile.REGTYPE
                        ti.size = exp_sz
                        tf.addfile(ti, io.BytesIO(bytes(data)))
                    except OSError:
                        continue
                    finally:
                        if fd >= 0: os.close(fd)
                        if cur >= 0: os.close(cur)
            sys.stdout.write(base64.b64encode(buf.getvalue()).decode())
        """)

        for batch in batches:
            req_payload = json.dumps(
                [{"path": e["path"], "bytes": e["bytes"], "mtime_ns": e["mtime_ns"]} for e in batch],
                separators=(",", ":"),
            )
            req_len = len(req_payload.encode("utf-8"))
            r = await self.run(
                handle,
                f"{shlex.quote(self.python())} -I -c {shlex.quote(pack_py)} {req_len}",
                timeout=180,
                stdin=req_payload,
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
                raw_tar = base64.b64decode(r.stdout)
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
            except (ValueError, tarfile.TarError, OSError) as exc:
                err_msg = f"batch unpack failed: {str(exc)[:200]}"
                for item in batch:
                    results[item["sha256"]] = ("error", err_msg)
                continue

            for item in batch:
                sha = item["sha256"]
                data = verified.get(item["path"])
                if data is None:
                    results[sha] = ("unstable", "file changed or failed integrity check")
                    continue
                uri = str(item["uri"])
                try:
                    if retry is not None:
                        await retry(lambda u=uri, b=data, sp=space: snapshots.save(u, sp, b))
                    else:
                        await snapshots.save(uri, space, data)
                    results[sha] = ("ok", "")
                except Exception as exc:  # noqa: BLE001
                    results[sha] = ("error", str(exc)[:200] or type(exc).__name__)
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
                encoded = base64.b64encode(chunk).decode()
                append_py = (
                    "import base64,sys;n=int(sys.argv[2]);c=[];g=0\n"
                    "while g<n:\n"
                    " p=sys.stdin.buffer.read(n-g)\n"
                    " if not p:break\n"
                    " c.append(p);g+=len(p)\n"
                    "open(sys.argv[1],'ab').write(base64.b64decode(b''.join(c)))"
                )
                r = await self.run(
                    handle,
                    f"{shlex.quote(self.python())} -I -c {shlex.quote(append_py)} {shlex.quote(tmp_name)} {len(encoded)}",
                    timeout=120,
                    stdin=encoded,
                )
                if r.exit_code != 0:
                    with contextlib.suppress(Exception):
                        await self.run(handle, f"rm -f {shlex.quote(tmp_name)}", timeout=20)
                    raise RuntimeError(f"restore chunk failed: {r.stderr.strip()[-300:]}")
                written += len(chunk)
                if on_progress is not None:
                    await on_progress()

        place_py = textwrap.dedent("""\
            import os, sys
            src, rel, mt, mode = sys.argv[1], sys.argv[2], int(sys.argv[3]), int(sys.argv[4])
            parts = [p for p in rel.split('/') if p and p != '.']
            cur = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
            try:
                for p in parts[:-1]:
                    try:
                        os.mkdir(p, 0o755, dir_fd=cur)
                    except FileExistsError:
                        pass
                    nxt = os.open(p, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                    os.close(cur); cur = nxt
                leaf = parts[-1]
                try:
                    if os.path.islink(os.path.join('.', rel)):
                        sys.exit(4)
                except OSError:
                    pass
                os.chmod(src, mode)
                if mt > 0:
                    os.utime(src, ns=(mt, mt))
                os.replace(src, leaf, dst_dir_fd=cur)
            finally:
                os.close(cur)
        """)
        r = await self.run(
            handle,
            f"{shlex.quote(self.python())} -I -c {shlex.quote(place_py)} {shlex.quote(tmp_name)} {shlex.quote(rel)} {int(mtime_ns)} {safe_mode}",
            timeout=60,
        )
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")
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
        """Restore small verified blobs into ``/work`` in size-limited gzipped tar batches over the exec channel.

        Verifies SHA-256 on storage read AND inside the sandbox on arrival, refuses symlinks/hardlinks and paths
        outside ``/work`` (or under ``.conclave``), and preserves nanosecond mtimes and safe modes.
        """
        from ..snapshots import SnapshotMissing

        if not items:
            return [], []
        normalized: list[dict] = []
        for item in items:
            rel = safe_user_path(str(item["path"]))
            normalized.append({**item, "path": rel})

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

        unpack_py = textwrap.dedent("""\
            import base64, errno, hashlib, io, json, os, posixpath, stat, sys, tarfile, uuid
            n = int(sys.argv[1]); chunks = []; got = 0
            while got < n:
                p = sys.stdin.buffer.read(n - got)
                if not p: break
                chunks.append(p); got += len(p)
            doc = json.loads(b''.join(chunks).decode('utf-8'))
            meta = doc['meta']
            raw = base64.b64decode(doc['tar'])
            placed = set()
            with tarfile.open(fileobj=io.BytesIO(raw), mode='r:gz') as tf:
                for m in tf:
                    if m.issym() or m.islnk() or m.isdev() or m.isfifo() or not m.isfile():
                        sys.stderr.write('unsafe tar member\\n'); sys.exit(4)
                    if not m.name or m.name.startswith('/') or '\\x00' in m.name:
                        sys.stderr.write('unsafe tar path\\n'); sys.exit(4)
                    rel = posixpath.normpath(m.name)
                    if rel == '..' or rel.startswith('../') or rel == '.conclave' or rel.startswith('.conclave/'):
                        sys.stderr.write('unsafe tar path\\n'); sys.exit(4)
                    spec = meta.get(rel)
                    if spec is None:
                        sys.stderr.write('unexpected tar member\\n'); sys.exit(4)
                    exp_sha, mt, mode = str(spec[0]), int(spec[1]), int(spec[2])
                    f = tf.extractfile(m)
                    if f is None:
                        sys.stderr.write('unreadable member\\n'); sys.exit(1)
                    data = f.read()
                    if hashlib.sha256(data).hexdigest() != exp_sha:
                        sys.stderr.write('sha256 mismatch\\n'); sys.exit(5)
                    parts = [p for p in rel.split('/') if p and p != '.']
                    cur = -1; fd = -1
                    tmp = f'.restore-{uuid.uuid4().hex[:10]}'
                    try:
                        cur = os.open('.', os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
                        for p in parts[:-1]:
                            try:
                                os.mkdir(p, 0o755, dir_fd=cur)
                            except FileExistsError:
                                pass
                            nxt = os.open(p, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
                            os.close(cur); cur = nxt
                        leaf = parts[-1]
                        try:
                            if stat.S_ISLNK(os.lstat(leaf, dir_fd=cur).st_mode):
                                sys.stderr.write('refusing symlink target\\n'); sys.exit(4)
                        except FileNotFoundError:
                            pass
                        fd = os.open(tmp, os.O_CREAT | os.O_EXCL | os.O_WRONLY | os.O_NOFOLLOW, 0o600, dir_fd=cur)
                        mv = memoryview(data); written = 0
                        while written < len(data):
                            written += os.write(fd, mv[written:])
                        os.fchmod(fd, mode)
                        if mt > 0:
                            os.utime(fd, ns=(mt, mt))
                        os.close(fd); fd = -1
                        os.replace(tmp, leaf, src_dir_fd=cur, dst_dir_fd=cur)
                        placed.add(rel)
                    except OSError as exc:
                        if fd >= 0:
                            os.close(fd); fd = -1
                        try:
                            os.unlink(tmp, dir_fd=cur)
                        except OSError:
                            pass
                        sys.stderr.write(str(exc) + '\\n')
                        sys.exit(4 if exc.errno in (errno.ELOOP, errno.ENOTDIR) else 1)
                    finally:
                        if fd >= 0: os.close(fd)
                        if cur >= 0: os.close(cur)
            if len(placed) != len(meta):
                sys.stderr.write('incomplete restore\\n'); sys.exit(1)
        """)

        restored: list[str] = []
        missing: list[str] = []
        for batch in batches:
            buf = io.BytesIO()
            meta: dict[str, list] = {}
            loaded_paths: list[str] = []
            with tarfile.open(fileobj=buf, mode="w:gz", compresslevel=1) as tf:
                for item in batch:
                    rel = item["path"]
                    sha = str(item["sha256"])
                    try:
                        data = await snapshots.load(str(item["uri"]), sha)
                    except SnapshotMissing:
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
            payload = json.dumps(
                {"meta": meta, "tar": base64.b64encode(buf.getvalue()).decode()},
                separators=(",", ":"),
            )
            payload_len = len(payload.encode("utf-8"))
            r = await self.run(
                handle,
                f"{shlex.quote(self.python())} -I -c {shlex.quote(unpack_py)} {payload_len}",
                timeout=180,
                stdin=payload,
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

    # Background commands. Each holds a lock on its own file for as long as it lives; the kernel lets go of it however
    # the command ends, so nobody has to trust a process number or be allowed to signal it.

    async def start_job(self, handle: dict, job_id: str, command: str) -> None:
        py = textwrap.dedent("""\
            import fcntl, os, subprocess, sys
            job, command = sys.argv[1:3]
            os.makedirs(os.path.dirname(job), exist_ok=True)
            lock = os.open(job + '.lock', os.O_CREAT | os.O_RDWR, 0o600)
            fcntl.flock(lock, fcntl.LOCK_EX)
            log = os.open(job + '.log', os.O_CREAT | os.O_WRONLY | os.O_APPEND, 0o600)
            subprocess.Popen(
                ['sh', '-c', 'sh -c "$1"; echo $? > "$2"', 'sh', command, job + '.exit'],
                stdin=subprocess.DEVNULL, stdout=log, stderr=log, start_new_session=True, pass_fds=[lock],
            )
        """)
        script = f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} .conclave/jobs/{job_id} {shlex.quote(command)}"
        r = await self.run(handle, script, timeout=30, cpu_seconds=JOB_CPU_SECONDS)
        if r.exit_code != 0:
            raise RuntimeError(r.stderr.strip()[:300])

    async def _jobs(self, handle: dict, job_id: str = "") -> list[dict]:
        py = textwrap.dedent("""\
            import fcntl, glob, json, os, sys
            only, most = sys.argv[1], int(sys.argv[2])
            out = []
            for path in sorted(glob.glob('.conclave/jobs/' + (only or '*') + '.lock')):
                job = path[:-5]
                code, log = None, ''
                try:
                    with open(job + '.exit') as f:
                        code = int(f.read().strip() or -1)
                    state = 'done'
                except (OSError, ValueError):
                    with open(path) as f:
                        try:
                            fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
                            state, code = 'done', -1
                        except OSError:
                            state = 'running'
                if only:
                    with open(job + '.log', 'rb') as f:
                        f.seek(max(0, os.path.getsize(job + '.log') - most))
                        log = f.read().decode('utf-8', 'replace')
                out.append({'state': state, 'exit_code': code, 'log_tail': log})
            print(json.dumps(out))
        """)
        r = await self.run(
            handle, f"{shlex.quote(self.python())} -I -c {shlex.quote(py)} {shlex.quote(job_id)} {MAX_OUTPUT}", timeout=30
        )
        try:
            return list(json.loads(r.stdout)) if r.exit_code == 0 else []
        except ValueError:
            return []

    async def job_status(self, handle: dict, job_id: str) -> dict:
        found = await self._jobs(handle, job_id)
        if not found:
            raise FileNotFoundError("unknown job")
        return found[0]

    async def jobs_running(self, handle: dict) -> bool:
        """Whether a command started in the background is still going."""
        return any(j.get("state") == "running" for j in await self._jobs(handle))
