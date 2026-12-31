from __future__ import annotations

import asyncio
import base64
import contextlib
import io
import shlex
import tarfile
import tempfile
import uuid
from collections.abc import Awaitable, Callable
from typing import TYPE_CHECKING

from sandbox_mcp.backends.base.limits import BATCH_MAX_FILES, PART_BYTES
from sandbox_mcp.backends.base.paths import SandboxPathError, safe_path, safe_user_path

if TYPE_CHECKING:
    from sandbox_mcp.snapshots.store import SnapshotStore


_S3_BATCH_CONCURRENCY = 16


class SnapshotRestores:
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
