from __future__ import annotations

import contextlib
import errno
import os
import stat
import tarfile
from typing import Any

from sandbox_mcp.backends.fs_ops.paths import FsPathError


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
