from __future__ import annotations

import asyncio
import base64
import contextlib
import hashlib
import io
import json
import shlex
import tarfile
import tempfile
import uuid
from collections.abc import Awaitable, Callable
from typing import TYPE_CHECKING, Any

from sandbox_mcp.backends.base.limits import BATCH_MAX_FILES, PART_BYTES
from sandbox_mcp.backends.base.paths import SandboxPathError, safe_path, safe_user_path

if TYPE_CHECKING:
    from sandbox_mcp.snapshots.store import SnapshotStore


_S3_BATCH_CONCURRENCY = 16


class SnapshotTransfers:
    async def _read_part(self, handle: dict, path: str, start: int, size: int) -> bytes:
        r = await self._run_fs_op_raw(
            handle, "read_part", {"rel": path, "start": int(start), "size": int(size)}, timeout=120
        )
        if r.exit_code != 0:
            raise RuntimeError(f"read failed: {r.stderr.strip()[-300:]}")
        return base64.b64decode(json.loads(r.stdout)["b64"])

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
            {
                "rel": rel,
                "exp_sz": int(expected_size),
                "exp_mt": int(expected_mtime_ns),
                "limit": int(max_bytes),
            },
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
            chunk = await self._read_part_checked(
                handle, rel, 0, max(1, expected_size), expected_size, expected_mtime_ns
            )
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
                    handle,
                    rel,
                    offset,
                    min(PART_BYTES, expected_size - offset),
                    expected_size,
                    expected_mtime_ns,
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
            valid.append(
                {**entry, "path": rel, "bytes": sz, "mtime_ns": int(entry["mtime_ns"]), "sha256": sha}
            )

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
                {
                    "items": [
                        {"path": e["path"], "bytes": e["bytes"], "mtime_ns": e["mtime_ns"]} for e in batch
                    ]
                },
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
                        if (
                            member.issym()
                            or member.islnk()
                            or member.isdev()
                            or member.isfifo()
                            or not member.isfile()
                        ):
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
                    except Exception as exc:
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
        from sandbox_mcp.snapshots.digests import SnapshotMissing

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
