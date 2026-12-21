"""What every sandbox backend provides, and the shell recipes they share.

Backends only need to create, run a command, and destroy. Files move through the command channel as base64,
so the same recipes work over a local subprocess, ``docker exec`` and the Kubernetes exec API, and binary
content never depends on a transport's stdin handling.
"""

from __future__ import annotations

import base64
import os
import posixpath
import shlex
import textwrap
from abc import ABC, abstractmethod
from dataclasses import dataclass

WORKDIR = "/work"
MAX_OUTPUT = 20_000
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

    @abstractmethod
    async def create(self, sandbox_id: str, template: str) -> dict:
        """Start a sandbox; return a handle (JSON) used for every later call."""

    @abstractmethod
    async def run(self, handle: dict, script: str, timeout: int, stdin: str | None = None) -> ExecResult:
        """Run ``sh -c script`` in the work folder as the sandbox user, killed after ``timeout`` seconds."""

    @abstractmethod
    async def destroy(self, handle: dict) -> None: ...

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

    async def start_job(self, handle: dict, job_id: str, command: str) -> None:
        j = f".conclave/jobs/{job_id}"
        inner = shlex.quote(f"{command}; echo $? > {j}.exit")
        # mkdir first, on its own: "a && b &" would send both to the background and race the pid file.
        script = f"mkdir -p .conclave/jobs || exit 1; nohup sh -c {inner} > {j}.log 2>&1 & echo $! > {j}.pid"
        r = await self.run(handle, script, timeout=30)
        if r.exit_code != 0:
            raise RuntimeError(r.stderr.strip()[:300])

    async def job_status(self, handle: dict, job_id: str) -> dict:
        j = f".conclave/jobs/{shlex.quote(job_id)}"
        script = (
            f"test -f {j}.pid || {{ echo 'unknown job' >&2; exit 2; }}; "
            f"if test -f {j}.exit; then echo \"done $(cat {j}.exit)\"; "
            f"elif kill -0 $(cat {j}.pid) 2>/dev/null; then echo running; else echo 'done -1'; fi; "
            f"tail -c {MAX_OUTPUT} {j}.log"
        )
        r = await self.run(handle, script, timeout=30)
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip())
        first, _, log = r.stdout.partition("\n")
        parts = first.split()
        return {"state": parts[0], "exit_code": int(parts[1]) if len(parts) > 1 else None, "log_tail": log}
