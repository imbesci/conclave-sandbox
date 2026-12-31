from __future__ import annotations

import asyncio
import contextlib
import os
import stat
import subprocess
import sys
import uuid
from pathlib import Path
from typing import TYPE_CHECKING

from sandbox_mcp.backends.base.paths import SandboxPathError, safe_path
from sandbox_mcp.backends.fs_ops import dispatch, hashing, paths
from sandbox_mcp.snapshots.digests import SnapshotChanged

if TYPE_CHECKING:
    from sandbox_mcp.snapshots.store import SnapshotStore


class WorkFiles:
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
        try:
            return paths.open_rel_safe(work, rel_path)
        except paths.FsPathError as exc:
            raise SandboxPathError(str(exc)) from exc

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
        known_compact = {
            p: [int(m.get("bytes", -1)), int(m.get("mtime_ns", -1))]
            for p, m in known.items()
            if isinstance(m, dict)
        }
        raw = hashing.scan_work(
            work,
            known_compact,
            max_files=max_files,
            max_file_bytes=max_file_bytes,
            interim=interim,
            check_open=check_open_write,
            own_paths=own_paths,
            settle_ns=int(max(0.0, settle_seconds) * 1_000_000_000),
            expected_mark=expected_mark,
            control_dir="",
            ended=ended,
            open_writer_fn=lambda: self._open_for_write(work),
            do_hash=False,
        )
        return {
            "unchanged": {p: known[p] for p in raw["unchanged"] if p in known},
            "changed": raw["changed"],
            "deleted": raw["deleted"],
            "unstable": raw["unstable"],
            "over_limit": [(str(p), str(r)) for p, r in raw["over_limit"]],
            "workspace_lost": raw["workspace_lost"],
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
        return hashing.hash_file(work, rel_path, expected_size, expected_mtime_ns, max_bytes)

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
            except Exception as exc:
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
        from sandbox_mcp.snapshots.digests import SnapshotMissing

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
        dispatch.unlock_tree_safe(str(root_dir))
