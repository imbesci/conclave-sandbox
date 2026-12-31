from __future__ import annotations

import contextlib
import hashlib
import io
import os
import stat
import tarfile
import uuid
from typing import Any

from sandbox_mcp.backends.fs_ops.paths import FsPathError, open_rel_safe, safe_rel
from sandbox_mcp.backends.fs_ops.transfers import _open_dir_component


def pack_batch(work: str, items: list[dict[str, Any]]) -> bytes:
    buf = io.BytesIO()
    with tarfile.open(fileobj=buf, mode="w:gz", compresslevel=1) as tf:
        for it in items:
            rel, exp_sz, exp_mt = str(it["path"]), int(it["bytes"]), int(it["mtime_ns"])
            try:
                fd, cur, leaf = open_rel_safe(work, rel)
            except (OSError, FsPathError):
                continue
            try:
                st1 = os.fstat(fd)
                if not stat.S_ISREG(st1.st_mode) or st1.st_size != exp_sz or st1.st_mtime_ns != exp_mt:
                    continue
                data = bytearray()
                while len(data) <= exp_sz:
                    part = os.read(fd, max(65536, exp_sz - len(data) + 1))
                    if not part:
                        break
                    data.extend(part)
                if len(data) != exp_sz:
                    continue
                st2 = os.fstat(fd)
                stl = os.lstat(leaf, dir_fd=cur)
                if st2.st_size != exp_sz or st2.st_mtime_ns != exp_mt or stl.st_ino != st1.st_ino:
                    continue
                ti = tarfile.TarInfo(name=rel)
                ti.type = tarfile.REGTYPE
                ti.size = exp_sz
                tf.addfile(ti, io.BytesIO(bytes(data)))
            except OSError:
                continue
            finally:
                os.close(fd)
                os.close(cur)
    return buf.getvalue()


def unpack_batch(work: str, meta: dict[str, list[Any]], raw_tar: bytes) -> None:
    placed: set[str] = set()
    with tarfile.open(fileobj=io.BytesIO(raw_tar), mode="r:gz") as tf:
        for m in tf:
            if m.issym() or m.islnk() or m.isdev() or m.isfifo() or not m.isfile():
                raise FsPathError("unsafe tar member")
            rel = safe_rel(m.name)
            if rel == ".conclave" or rel.startswith(".conclave/"):
                raise FsPathError("unsafe tar path")
            spec = meta.get(rel)
            if spec is None:
                raise FsPathError("unexpected tar member")
            exp_sha, mt, mode = str(spec[0]), int(spec[1]), int(spec[2])
            f = tf.extractfile(m)
            if f is None:
                raise RuntimeError("unreadable member")
            data = f.read()
            if hashlib.sha256(data).hexdigest() != exp_sha:
                raise ValueError("sha256 mismatch")
            parts = [p for p in rel.split("/") if p and p != "."]
            cur = -1
            fd = -1
            tmp = f".restore-{uuid.uuid4().hex[:10]}"
            try:
                cur = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
                for p in parts[:-1]:
                    with contextlib.suppress(FileExistsError):
                        os.mkdir(p, 0o755, dir_fd=cur)
                    nxt = _open_dir_component(cur, p)
                    os.close(cur)
                    cur = nxt
                leaf = parts[-1]
                with contextlib.suppress(FileNotFoundError):
                    if stat.S_ISLNK(os.lstat(leaf, dir_fd=cur).st_mode):
                        raise FsPathError("refusing symlink target")
                fd = os.open(tmp, os.O_CREAT | os.O_EXCL | os.O_WRONLY | os.O_NOFOLLOW, 0o600, dir_fd=cur)
                mv = memoryview(data)
                written = 0
                while written < len(data):
                    written += os.write(fd, mv[written:])
                os.fchmod(fd, mode)
                if mt > 0:
                    os.utime(fd, ns=(mt, mt))
                os.close(fd)
                fd = -1
                os.replace(tmp, leaf, src_dir_fd=cur, dst_dir_fd=cur)
                placed.add(rel)
            except (OSError, FsPathError):
                if fd >= 0:
                    os.close(fd)
                    fd = -1
                with contextlib.suppress(OSError):
                    if cur >= 0:
                        os.unlink(tmp, dir_fd=cur)
                raise
            finally:
                if fd >= 0:
                    os.close(fd)
                if cur >= 0:
                    os.close(cur)
    if len(placed) != len(meta):
        raise RuntimeError("incomplete restore")
