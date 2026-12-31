from __future__ import annotations

import contextlib
import hmac
import os
import stat
import uuid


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
