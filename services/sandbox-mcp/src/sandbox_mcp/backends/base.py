"""What every sandbox backend provides, and the shell recipes they share.

Backends only need to create, run a command, and destroy. Files move through the command channel as base64,
so the same recipes work over a local subprocess, ``docker exec`` and the Kubernetes exec API, and binary
content never depends on a transport's stdin handling.
"""

from __future__ import annotations

import base64
import json
import os
import posixpath
import shlex
import textwrap
from abc import ABC, abstractmethod
from dataclasses import dataclass

WORKDIR = "/work"
MAX_OUTPUT = 20_000
PART_BYTES = 4_000_000
JOB_CPU_SECONDS = 8 * 3600
MAX_EXPORT_BYTES = int(os.environ.get("CONCLAVE_SANDBOX_MAX_EXPORT_BYTES", str(10_000_000)))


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


class SandboxPathError(ValueError):
    pass


def safe_path(path: str) -> str:
    """A path inside /work. Absolute paths and ``..`` are refused before anything reaches the sandbox."""
    if not path or path.startswith("/") or "\x00" in path:
        raise SandboxPathError("use a path relative to the work folder")
    norm = posixpath.normpath(path)
    if norm == ".." or norm.startswith("../"):
        raise SandboxPathError("paths must stay inside the work folder")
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

    @abstractmethod
    async def destroy(self, handle: dict) -> None:
        """Stop everything in the sandbox and delete it with its files. Fine to call twice."""

    @abstractmethod
    def handle_for(self, sandbox_id: str) -> dict:
        """Enough of a handle to destroy a sandbox whose creation never finished."""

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
            r = await self.run(handle, f"{self.python()} -I -S -c {shlex.quote(sweep)}", timeout=20, trusted=True)
            if r.exit_code == 0 and r.stdout.strip() == "0":
                return
        raise RuntimeError("could not stop everything in the sandbox")

    # Shared recipes, built on run().

    async def put_file(self, handle: dict, path: str, data: bytes) -> None:
        rel = safe_path(path)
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
            raw = sys.stdin.buffer.read(int(sys.argv[2]))
            with open(dest, 'wb') as f:
                f.write(base64.b64decode(raw))
        """)
        script = f"python3 -c {shlex.quote(py)} {shlex.quote(rel)} {len(encoded)}"
        r = await self.run(handle, script, timeout=120, stdin=encoded)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise RuntimeError(f"write failed: {r.stderr.strip()[:300]}")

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
        script = f"python3 -c {shlex.quote(py)} {shlex.quote(rel)} {int(max_bytes)}"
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
                    out.append(f'd\\t0\\t{p}')
                for f in sorted(filenames):
                    fp = os.path.join(dirpath, f)
                    if os.path.islink(fp):
                        continue
                    p = f if rel_dir == '.' else rel_dir + '/' + f
                    out.append(f'f\\t{os.path.getsize(fp)}\\t{p}')
            print('\\n'.join(out[:500]))
        """)
        script = f"python3 -c {shlex.quote(py)} {shlex.quote(rel)}"
        r = await self.run(handle, script, timeout=30)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip()[:300] or path)
        out = []
        for line in r.stdout.splitlines():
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
                    if os.path.isabs(m.name) or norm == '..' or norm.startswith('..' + os.sep):
                        raise ValueError('unsafe tar path')
                    dest = os.path.realpath(os.path.join(root, norm))
                    if not (dest == root or dest.startswith(root + os.sep)):
                        raise ValueError('unsafe tar path')
                tf.extractall(root, members=members)
            os.remove(arch)
        """)
        return await self.run(handle, f"python3 -c {shlex.quote(py)} {shlex.quote(rel)}", timeout=120)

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
        r = await self.run(handle, f"{self.python()} -I -c {shlex.quote(py)} {int(max_bytes)} {int(max_files)}", timeout=300)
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

    async def unpack(self, handle: dict, archive: bytes) -> None:
        """Put a saved work folder back into a clean sandbox, in parts, with the same checks as any other archive."""
        name = ".conclave/session.tgz"
        await self.put_file(handle, name, archive[:PART_BYTES])
        for start in range(PART_BYTES, len(archive), PART_BYTES):
            part = base64.b64encode(archive[start : start + PART_BYTES]).decode()
            py = "import base64,sys;open(sys.argv[1],'ab').write(base64.b64decode(sys.stdin.buffer.read(int(sys.argv[2]))))"
            r = await self.run(handle, f"python3 -I -c {shlex.quote(py)} {name} {len(part)}", timeout=120, stdin=part)
            if r.exit_code != 0:
                raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")
        r = await self.extract_tar(handle, name)
        if r.exit_code != 0:
            raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")

    async def _read_part(self, handle: dict, path: str, start: int, size: int) -> bytes:
        py = (
            "import base64,os,sys;f=os.open(sys.argv[1],os.O_RDONLY|os.O_NOFOLLOW);os.lseek(f,int(sys.argv[2]),0)\n"
            "sys.stdout.write(base64.b64encode(os.read(f,int(sys.argv[3]))).decode())"
        )
        r = await self.run(handle, f"python3 -I -c {shlex.quote(py)} {shlex.quote(path)} {start} {size}", timeout=120)
        if r.exit_code != 0:
            raise RuntimeError(f"read failed: {r.stderr.strip()[-300:]}")
        return base64.b64decode(r.stdout)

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
        script = f"python3 -I -c {shlex.quote(py)} .conclave/jobs/{job_id} {shlex.quote(command)}"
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
        r = await self.run(handle, f"python3 -I -c {shlex.quote(py)} {shlex.quote(job_id)} {MAX_OUTPUT}", timeout=30)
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
