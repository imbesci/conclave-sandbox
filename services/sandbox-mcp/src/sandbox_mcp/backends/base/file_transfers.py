from __future__ import annotations

import base64
import contextlib
import json
import shlex
import uuid
from collections.abc import Awaitable, Callable

from sandbox_mcp.backends.base.limits import MAX_EXPORT_BYTES, PART_BYTES
from sandbox_mcp.backends.base.paths import SandboxPathError, safe_path
from sandbox_mcp.backends.base.results import ExecResult


class FileTransfers:
    async def _put_file_single(self, handle: dict, rel: str, data: bytes) -> None:
        r = await self._run_fs_op_raw(
            handle, "put_single", {"rel": rel, "b64": base64.b64encode(data).decode("ascii")}, timeout=120
        )
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise RuntimeError(f"write failed: {r.stderr.strip()[:300]}")

    async def _append_chunk(self, handle: dict, rel: str, chunk: bytes, *, err_prefix: str) -> None:
        r = await self._run_fs_op_raw(
            handle, "append_chunk", {"rel": rel, "b64": base64.b64encode(chunk).decode("ascii")}, timeout=120
        )
        if r.exit_code != 0:
            raise RuntimeError(f"{err_prefix}: {r.stderr.strip()[-300:]}")

    async def put_file(self, handle: dict, path: str, data: bytes) -> None:
        rel = safe_path(path)
        if len(data) <= PART_BYTES:
            await self._put_file_single(handle, rel, data)
            return
        tmp_name = f".conclave/.put-{uuid.uuid4().hex[:12]}"
        try:
            await self._put_file_single(handle, tmp_name, data[:PART_BYTES])
            for start in range(PART_BYTES, len(data), PART_BYTES):
                await self._append_chunk(
                    handle, tmp_name, data[start : start + PART_BYTES], err_prefix="write chunk failed"
                )
            r = await self._run_fs_op_raw(handle, "place_file", {"src": tmp_name, "rel": rel}, timeout=60)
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
        r = await self._run_fs_op_raw(handle, "get_file", {"rel": rel, "limit": int(max_bytes)}, timeout=120)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip()[:300] or path)
        return base64.b64decode(json.loads(r.stdout)["b64"])

    async def list_files(self, handle: dict, path: str = ".") -> list[dict]:
        rel = safe_path(path)
        r = await self._run_fs_op_raw(handle, "list_files", {"rel": rel}, timeout=30)
        if r.exit_code == 4:
            raise SandboxPathError("paths must stay inside the work folder")
        if r.exit_code != 0:
            raise FileNotFoundError(r.stderr.strip()[:300] or path)
        return list(json.loads(r.stdout)["files"])

    async def extract_tar(self, handle: dict, archive_path: str) -> ExecResult:
        """Safely extract a snapshot archive: refuse absolute paths, '..' segments, symlinks and device nodes."""
        rel = safe_path(archive_path)
        return await self._run_fs_op_raw(handle, "extract_tar", {"rel": rel}, timeout=120)

    async def pack(self, handle: dict, max_bytes: int, max_files: int = 5000) -> tuple[bytes, list[str], int]:
        """The work folder as one archive: (bytes, names left out because they didn't fit, files kept)."""
        r = await self._run_fs_op_raw(
            handle, "pack_tar", {"limit": int(max_bytes), "most": int(max_files)}, timeout=300
        )
        try:
            told = json.loads(r.stdout)
            size, kept, skipped = (
                int(told["size"]),
                int(told["kept"]),
                [str(n)[:300] for n in told["skipped"]][:50],
            )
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
            await self._append_chunk(
                handle, name, archive[start : start + PART_BYTES], err_prefix="restore failed"
            )
            if on_progress is not None:
                await on_progress()
        r = await self.extract_tar(handle, name)
        if r.exit_code != 0:
            raise RuntimeError(f"restore failed: {r.stderr.strip()[-300:]}")
