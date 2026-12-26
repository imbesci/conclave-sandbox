"""Single-source-of-truth sandbox filesystem operations (with ``O_NOFOLLOW`` dir_fd walks for workspace scan/mark/restore).

Used directly in-process by ``LocalBackend`` and shipped via stdin over ``python -I`` by remote
``Backend`` implementations (Docker / Kubernetes), eliminating code drift and duplication.
Must import ONLY Python standard library modules so it runs inside isolated ``python -I`` sandboxes.
"""

from __future__ import annotations

import base64
import contextlib
import errno
import fcntl
import glob
import hashlib
import hmac
import io
import os
import posixpath
import signal
import stat
import subprocess
import tarfile
import time
import uuid
from collections.abc import Callable
from typing import Any

UNREADABLE_NAME = "its name isn't readable text; rename it to have it saved"
STREAM_CHUNK = 1024 * 1024


class FsPathError(ValueError):
    """Raised when a path escapes the sandbox work folder or traverses a symlink."""


def readable_name(name: str) -> str | None:
    """How to show a file name that isn't valid text (from an old zip, say), or None when fine."""
    shown = os.fsencode(name).decode("utf-8", "replace")
    return None if shown == name else shown


def safe_rel(path: str) -> str:
    if not path or path.startswith("/") or "\x00" in path:
        raise FsPathError("use a path relative to the work folder")
    norm = posixpath.normpath(path)
    if norm == ".." or norm.startswith("../"):
        raise FsPathError("paths must stay inside the work folder")
    return norm


def open_rel_safe(work: str, rel_path: str, *, allow_conclave: bool = False) -> tuple[int, int, str]:
    """Walk ``rel_path`` under ``work`` with ``O_DIRECTORY | O_NOFOLLOW`` and open leaf with ``O_NOFOLLOW | O_NONBLOCK``."""
    rel = safe_rel(rel_path)
    parts = [p for p in rel.split("/") if p and p != "."]
    if not parts or (not allow_conclave and parts[0] == ".conclave"):
        raise FsPathError("paths must stay inside the work folder")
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


def write_mark(work: str, mark: str) -> None:
    """Atomically write read-only ``.conclave/workspace_mark`` without following symlinks."""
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


def check_mark(work: str, control_dir: str, expected_mark: str) -> str:
    """Return ``'ended'``, ``'ok'``, or ``'bad'``."""
    if control_dir and os.path.exists(os.path.join(control_dir, "ended")):
        return "ended"
    if not expected_mark:
        return "ok"
    flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
    root = cdir = fd = -1
    try:
        root = os.open(work, flags)
        cdir = os.open(".conclave", flags, dir_fd=root)
        fd = os.open("workspace_mark", os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=cdir)
        st = os.fstat(fd)
        if not stat.S_ISREG(st.st_mode) or st.st_size > 256:
            return "bad"
        actual = os.read(fd, 256).decode("utf-8", "replace").strip()
        return "ok" if hmac.compare_digest(actual.encode("utf-8"), expected_mark.encode("utf-8")) else "bad"
    except OSError:
        return "bad"
    finally:
        for f in (fd, cdir, root):
            if f >= 0:
                with contextlib.suppress(OSError):
                    os.close(f)


def _proc_open_for_write() -> set[tuple[int, int]]:
    open_write: set[tuple[int, int]] = set()
    if not os.path.isdir("/proc"):
        return open_write
    me = os.getpid()
    for name in os.listdir("/proc"):
        if not name.isdigit() or int(name) == me:
            continue
        fd_dir, info_dir = f"/proc/{name}/fd", f"/proc/{name}/fdinfo"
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
                        open_write.add((st.st_dev, st.st_ino))
            except (OSError, ValueError):
                continue
    return open_write


def hash_file(work: str, rel_path: str, exp_sz: int, exp_mt: int, limit: int) -> dict[str, Any] | None:
    """Compute SHA-256 of one regular file under ``work`` verifying size, mtime, and inode (None if changed)."""
    try:
        fd, parent_fd, leaf = open_rel_safe(work, rel_path)
    except (OSError, FsPathError):
        return None
    try:
        st1 = os.fstat(fd)
        if (
            not stat.S_ISREG(st1.st_mode)
            or st1.st_size != exp_sz
            or st1.st_mtime_ns != exp_mt
            or st1.st_size > limit
        ):
            return None
        h = hashlib.sha256()
        total = 0
        while chunk := os.read(fd, STREAM_CHUNK):
            total += len(chunk)
            if total > limit:
                return None
            h.update(chunk)
        st2 = os.fstat(fd)
        stl = os.lstat(leaf, dir_fd=parent_fd)
        if (
            total != exp_sz
            or st2.st_size != exp_sz
            or st2.st_mtime_ns != exp_mt
            or st2.st_ino != st1.st_ino
            or stl.st_ino != st1.st_ino
        ):
            return None
        return {"sha256": h.hexdigest(), "bytes": exp_sz, "mtime_ns": exp_mt, "mode": st1.st_mode & 0o777}
    except OSError:
        return None
    finally:
        os.close(fd)
        os.close(parent_fd)


def scan_work(
    work: str,
    known_compact: dict[str, list[int]],
    *,
    max_files: int,
    max_file_bytes: int,
    interim: bool,
    check_open: bool,
    own_paths: set[str],
    settle_ns: int,
    expected_mark: str,
    control_dir: str,
    ended: bool = False,
    open_writer_fn: Callable[[], tuple[set[int], set[tuple[int, int]]]] | None = None,
    do_hash: bool = False,
) -> dict[str, Any]:
    """Compare ``work`` against ``known_compact`` without following symlinks."""
    lost = {"unchanged": [], "changed": [], "deleted": [], "unstable": [], "over_limit": [], "workspace_lost": True}
    if ended or check_mark(work, control_dir, expected_mark) != "ok":
        return lost

    now_ns = time.time_ns()
    hard_cap = max(max_files * 4, 20_000)
    seen: list[tuple[str, int, int, int, int, int]] = []
    over_limit: list[list[str]] = []

    def walk(dfd: int, prefix: str) -> None:
        if len(seen) >= hard_cap:
            return
        try:
            with os.scandir(dfd) as it:
                entries = sorted(it, key=lambda e: e.name)
        except OSError:
            return
        for e in entries:
            if len(seen) >= hard_cap:
                break
            name = e.name
            if (not prefix and name == ".conclave") or name == "__pycache__":
                continue
            shown = readable_name(name)
            if shown is not None:
                over_limit.append([f"{prefix}/{shown}" if prefix else shown, UNREADABLE_NAME])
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

    root_fd = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
    try:
        walk(root_fd, "")
    finally:
        os.close(root_fd)

    if len(seen) > max_files:
        seen.sort(key=lambda x: (x[1], x[0]))
        for rel, *_ in seen[max_files:]:
            over_limit.append([rel, "exceeds file count limit"])
        seen = seen[:max_files]
    seen.sort(key=lambda x: x[0])

    unchanged: list[str] = []
    candidates: list[tuple[str, int, int, int, int, int]] = []
    unstable: list[str] = []
    seen_paths: set[str] = set()

    # Remote /proc scan checks open-for-write before unchanged; local defers lsof until candidates exist.
    inos: set[int] = set()
    dev_inos: set[tuple[int, int]] = _proc_open_for_write() if (check_open and open_writer_fn is None) else set()

    for item in seen:
        rel, size, mtime_ns, mode, dev, ino = item
        seen_paths.add(rel)
        if check_open and open_writer_fn is None and (dev, ino) in dev_inos:
            unstable.append(rel)
            continue
        prev = known_compact.get(rel)
        if prev is not None and prev[0] == size and prev[1] == mtime_ns:
            unchanged.append(rel)
        else:
            candidates.append(item)

    if check_open and open_writer_fn is not None and candidates:
        inos, dev_inos = open_writer_fn()

    changed: list[dict[str, Any]] = []
    for rel, size, mtime_ns, mode, dev, ino in candidates:
        if check_open and (ino in inos or (dev, ino) in dev_inos):
            unstable.append(rel)
            continue
        if (interim or (check_open and rel not in own_paths)) and (now_ns - mtime_ns) < settle_ns:
            unstable.append(rel)
            continue
        if size > max_file_bytes:
            over_limit.append([rel, f"exceeds {max_file_bytes // 1_000_000} MB file size limit"])
            continue
        if do_hash:
            hashed = hash_file(work, rel, size, mtime_ns, max_file_bytes)
            if hashed is None:
                unstable.append(rel)
                continue
            changed.append({"path": rel, **hashed})
        else:
            changed.append({"path": rel, "bytes": size, "mtime_ns": mtime_ns, "mode": mode, "sha256": None})

    if check_mark(work, control_dir, expected_mark) != "ok":
        return lost
    deleted = sorted(p for p in known_compact if p not in seen_paths)
    return {
        "unchanged": unchanged,
        "changed": changed,
        "deleted": deleted,
        "unstable": unstable,
        "over_limit": over_limit,
        "workspace_lost": False,
    }


def read_part_checked(work: str, rel: str, off: int, sz: int, exp_sz: int, exp_mt: int) -> bytes | None:
    try:
        fd, parent_fd, leaf = open_rel_safe(work, rel)
    except (OSError, FsPathError):
        return None
    try:
        st1 = os.fstat(fd)
        if not stat.S_ISREG(st1.st_mode) or st1.st_size != exp_sz or st1.st_mtime_ns != exp_mt:
            return None
        os.lseek(fd, off, 0)
        chunk = os.read(fd, sz)
        st2 = os.fstat(fd)
        stl = os.lstat(leaf, dir_fd=parent_fd)
        if st2.st_size != exp_sz or st2.st_mtime_ns != exp_mt or stl.st_ino != st1.st_ino:
            return None
        return chunk
    except OSError:
        return None
    finally:
        os.close(fd)
        os.close(parent_fd)


def put_single(work: str, rel: str, data: bytes) -> None:
    root = os.path.realpath(work)
    parts = [p for p in rel.split("/") if p and p != "."]
    cur = root
    for part in parts[:-1]:
        cur = os.path.join(cur, part)
        if os.path.islink(cur):
            raise FsPathError("escapes work folder")
        if os.path.exists(cur):
            rp = os.path.realpath(cur)
            if not (rp == root or rp.startswith(root + os.sep)):
                raise FsPathError("escapes work folder")
    dest = os.path.abspath(os.path.join(root, rel))
    parent = os.path.dirname(dest)
    os.makedirs(parent, exist_ok=True)
    rp = os.path.realpath(parent)
    if not (rp == root or rp.startswith(root + os.sep)) or os.path.islink(dest):
        raise FsPathError("escapes work folder")
    with open(dest, "wb") as f:
        f.write(data)


def _open_dir_component(cur: int, part: str) -> int:
    try:
        return os.open(part, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=cur)
    except OSError as exc:
        if exc.errno == errno.ELOOP:
            raise FsPathError(str(exc)) from exc
        if exc.errno == errno.ENOTDIR:
            with contextlib.suppress(OSError):
                if stat.S_ISLNK(os.lstat(part, dir_fd=cur).st_mode):
                    raise FsPathError(str(exc)) from exc
        raise


def place_file(work: str, src: str, rel: str, *, mtime_ns: int = 0, mode: int = 0) -> None:
    parts = [p for p in rel.split("/") if p and p != "."]
    cur = os.open(work, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
    try:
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
        src_path = os.path.join(work, src)
        if mode:
            os.chmod(src_path, mode)
        if mtime_ns > 0:
            os.utime(src_path, ns=(mtime_ns, mtime_ns))
        os.replace(src_path, leaf, dst_dir_fd=cur)
    finally:
        os.close(cur)


def get_file(work: str, rel: str, limit: int) -> bytes:
    root = os.path.realpath(work)
    cand = os.path.join(root, rel)
    if os.path.islink(cand):
        raise FsPathError("escapes work folder")
    if not os.path.isfile(cand):
        raise FileNotFoundError("not a file")
    rp = os.path.realpath(cand)
    if not (rp == root or rp.startswith(root + os.sep)):
        raise FsPathError("escapes work folder")
    if os.path.getsize(rp) > limit:
        raise ValueError("file too large")
    with open(rp, "rb") as f:
        return f.read()


def list_files(work: str, rel: str) -> list[dict[str, Any]]:
    root = os.path.realpath(work)
    base = os.path.join(root, rel)
    if os.path.islink(base):
        raise FsPathError("escapes work folder")
    rp = os.path.realpath(base)
    if not (rp == root or rp.startswith(root + os.sep)):
        raise FsPathError("escapes work folder")
    if not os.path.isdir(rp):
        raise FileNotFoundError("not a directory")

    def shown(p: str) -> str:
        text = os.fsencode(p).decode("utf-8", "replace")
        return "".join(c if ord(c) > 31 and ord(c) != 127 else "\ufffd" for c in text)

    out: list[dict[str, Any]] = []
    for dirpath, dirnames, filenames in os.walk(rp, followlinks=False):
        rel_dir = os.path.relpath(dirpath, rp)
        depth = 0 if rel_dir == "." else rel_dir.count(os.sep) + 1
        dirnames[:] = sorted(
            d
            for d in dirnames
            if not (rel_dir == "." and d == ".conclave")
            and not os.path.islink(os.path.join(dirpath, d))
            and depth < 3
        )
        for d in dirnames:
            p = d if rel_dir == "." else rel_dir + "/" + d
            out.append({"path": shown(p), "type": "dir", "bytes": 0})
        for f in sorted(filenames):
            fp = os.path.join(dirpath, f)
            if os.path.islink(fp):
                continue
            p = f if rel_dir == "." else rel_dir + "/" + f
            try:
                size = os.path.getsize(fp)
            except OSError:
                continue
            out.append({"path": shown(p), "type": "file", "bytes": size})
    return out[:500]


def extract_tar(work: str, archive_rel: str) -> None:
    root = os.path.realpath(work)
    arch = os.path.join(root, archive_rel)
    with tarfile.open(arch, "r:gz") as tf:
        members = tf.getmembers()
        for m in members:
            if m.issym() or m.islnk() or m.isdev():
                raise ValueError("unsafe tar member")
            norm = os.path.normpath(m.name)
            if (
                os.path.isabs(m.name)
                or norm in ("..", ".conclave")
                or norm.startswith((".." + os.sep, ".conclave" + os.sep))
            ):
                raise ValueError("unsafe tar path")
            dest = os.path.realpath(os.path.join(root, norm))
            if not (dest == root or dest.startswith(root + os.sep)):
                raise ValueError("unsafe tar path")
        tf.extractall(root, members=members)
    os.remove(arch)


def pack_tar(work: str, limit: int, most: int) -> dict[str, Any]:
    found, skipped = [], []
    for folder, names, files in os.walk(work, followlinks=False):
        rel_f = os.path.relpath(folder, work)
        if rel_f == ".":
            names[:] = [n for n in names if n != ".conclave"]
        names[:] = [n for n in names if n != "__pycache__" and not os.path.islink(os.path.join(folder, n))]
        for n in files:
            path = os.path.join(folder, n)
            if os.path.isfile(path) and not os.path.islink(path):
                rel = n if rel_f == "." else f"{rel_f}/{n}"
                found.append((os.path.getsize(path), rel, path))
    os.makedirs(os.path.join(work, ".conclave"), exist_ok=True)
    out_path = os.path.join(work, ".conclave/session.tgz")
    room, kept = limit * 4, 0
    with tarfile.open(out_path, "w:gz", compresslevel=3) as tar:
        for size, rel, full in sorted(found):
            if kept >= most or size > room or os.path.getsize(out_path) + size // 20 > limit:
                skipped.append(rel)
                continue
            tar.add(full, arcname=f"./{rel}", recursive=False)
            room -= size
            kept += 1
    return {"size": os.path.getsize(out_path), "skipped": skipped[:50], "kept": kept}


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


def start_job(work: str, job_rel: str, command: str) -> None:
    job = os.path.join(work, job_rel)
    os.makedirs(os.path.dirname(job), exist_ok=True)
    lock = os.open(job + ".lock", os.O_CREAT | os.O_RDWR, 0o600)
    fcntl.flock(lock, fcntl.LOCK_EX)
    log = os.open(job + ".log", os.O_CREAT | os.O_WRONLY | os.O_APPEND, 0o600)
    subprocess.Popen(
        ["sh", "-c", 'sh -c "$1"; echo $? > "$2"', "sh", command, job + ".exit"],
        cwd=work,
        stdin=subprocess.DEVNULL,
        stdout=log,
        stderr=log,
        start_new_session=True,
        pass_fds=[lock],
    )


def list_jobs(work: str, only: str, most: int) -> list[dict[str, Any]]:
    out = []
    prefix = os.path.join(work, ".conclave/jobs/")
    for path in sorted(glob.glob(prefix + (only or "*") + ".lock")):
        job = path[:-5]
        code, log = None, ""
        try:
            with open(job + ".exit") as f:
                code = int(f.read().strip() or -1)
            state = "done"
        except (OSError, ValueError):
            with open(path) as f:
                try:
                    fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
                    state, code = "done", -1
                except OSError:
                    state = "running"
        if only:
            with open(job + ".log", "rb") as f:
                f.seek(max(0, os.path.getsize(job + ".log") - most))
                log = f.read().decode("utf-8", "replace")
        out.append({"state": state, "exit_code": code, "log_tail": log})
    return out


def stop_processes_proc() -> int:
    mine = os.getsid(0)

    def read_stat(pid: int) -> tuple[bytes, int, int]:
        with open(f"/proc/{pid}/stat", "rb") as f:
            rest = f.read().rpartition(b")")[2].split()
        return rest[0], int(rest[1]), int(rest[3])

    keep = {1}
    try:
        with open("/proc/1/comm", "rb") as f:
            init_comm = f.read().strip()
    except OSError:
        init_comm = b""
    if init_comm != b"sleep":
        for pid in sorted(int(n) for n in os.listdir("/proc") if n.isdigit() and n != "1"):
            try:
                _, ppid, _ = read_stat(pid)
                if ppid == 1:
                    with open(f"/proc/{pid}/cmdline", "rb") as cf:
                        if cf.read() == b"sleep\x00infinity\x00":
                            keep.add(pid)
                            break
            except OSError:
                continue
    for name in os.listdir("/proc"):
        if not name.isdigit() or int(name) in keep:
            continue
        try:
            state, _, sid = read_stat(int(name))
        except OSError:
            continue
        if state != b"Z" and sid != mine:
            with contextlib.suppress(OSError):
                os.kill(int(name), signal.SIGKILL)
    left = 0
    for name in os.listdir("/proc"):
        if not name.isdigit() or int(name) in keep:
            continue
        try:
            state, _, sid = read_stat(int(name))
            left += state != b"Z" and sid != mine
        except OSError:
            continue
    return left


def unlock_tree_safe(root_dir: str) -> None:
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


def dispatch_remote(op: str, args: dict[str, Any]) -> Any:
    """Remote CLI entry point executed inside container/pod sandboxes (cwd is work dir)."""
    if op == "write_mark":
        write_mark(".", args["mark"])
        return {"ok": True}
    if op == "check_mark":
        return {"verdict": check_mark(".", args.get("ctl", ""), args.get("expected", ""))}
    if op == "stop_processes":
        return {"left": stop_processes_proc()}
    if op == "put_single":
        put_single(".", args["rel"], base64.b64decode(args["b64"]))
        return {"ok": True}
    if op == "append_chunk":
        with open(args["rel"], "ab") as f:
            f.write(base64.b64decode(args["b64"]))
        return {"ok": True}
    if op == "place_file":
        place_file(".", args["src"], args["rel"], mtime_ns=int(args.get("mt", 0)), mode=int(args.get("mode", 0)))
        return {"ok": True}
    if op == "get_file":
        return {"b64": base64.b64encode(get_file(".", args["rel"], int(args["limit"]))).decode("ascii")}
    if op == "list_files":
        return {"files": list_files(".", args["rel"])}
    if op == "extract_tar":
        extract_tar(".", args["rel"])
        return {"ok": True}
    if op == "pack_tar":
        return pack_tar(".", int(args["limit"]), int(args["most"]))
    if op == "read_part":
        fd = os.open(args["rel"], os.O_RDONLY | os.O_NOFOLLOW)
        try:
            os.lseek(fd, int(args["start"]), 0)
            chunk = os.read(fd, int(args["size"]))
        finally:
            os.close(fd)
        return {"b64": base64.b64encode(chunk).decode("ascii")}
    if op == "scan_work":
        return scan_work(
            ".",
            args["known"],
            max_files=int(args["max_files"]),
            max_file_bytes=int(args["max_file_bytes"]),
            interim=bool(args["interim"]),
            check_open=bool(args["check_open"]),
            own_paths=set(args.get("own_paths") or ()),
            settle_ns=int(args["settle_ns"]),
            expected_mark=str(args.get("expected_mark") or ""),
            control_dir=str(args.get("control_dir") or ""),
            do_hash=True,
        )
    if op == "hash_file":
        res = hash_file(".", args["rel"], int(args["exp_sz"]), int(args["exp_mt"]), int(args["limit"]))
        return {"result": res}
    if op == "read_part_checked":
        chunk = read_part_checked(
            ".", args["rel"], int(args["off"]), int(args["sz"]), int(args["exp_sz"]), int(args["exp_mt"])
        )
        return {"b64": None if chunk is None else base64.b64encode(chunk).decode("ascii")}
    if op == "pack_batch":
        return {"b64": base64.b64encode(pack_batch(".", args["items"])).decode("ascii")}
    if op == "unpack_batch":
        unpack_batch(".", args["meta"], base64.b64decode(args["tar"]))
        return {"ok": True}
    if op == "start_job":
        start_job(".", args["job"], args["command"])
        return {"ok": True}
    if op == "list_jobs":
        return {"jobs": list_jobs(".", args.get("only", ""), int(args["most"]))}
    raise ValueError(f"unknown fs op: {op}")
