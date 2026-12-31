from __future__ import annotations

import json
from collections.abc import Awaitable, Callable

from sandbox_mcp.backends.base.limits import SMALL_FILE_BYTES
from sandbox_mcp.snapshots.digests import SnapshotMissing


class WorkspaceRestoring:
    async def _restore_manifest(
        self,
        sess: dict,
        handle: dict,
        *,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> tuple[list[str], list[str]]:
        """Load and verify the committed manifest JSON and restore every verified blob into ``/work``.

        Small files (``<= SMALL_FILE_BYTES``) are restored in size-limited tar batches; large files stream
        individually. Returns ``(restored_paths, missing_paths)``. Raises ``SnapshotMissing`` if the manifest
        itself is missing, corrupted, or fails scope verification.
        """
        raw = await self.snapshots.load(sess["snapshot_uri"], sess["snapshot_sha"])
        try:
            doc = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, ValueError) as exc:
            raise SnapshotMissing("corrupt manifest json") from exc
        if (
            not isinstance(doc, dict)
            or doc.get("version") != 1
            or doc.get("session_id") != sess["session_id"]
            or doc.get("space_id") != sess["space_id"]
            or int(doc.get("epoch", -1)) != int(sess["epoch"])
        ):
            raise SnapshotMissing("manifest scope mismatch")
        files = doc.get("files")
        if not isinstance(files, dict):
            raise SnapshotMissing("manifest files invalid")
        specs: list[dict] = []
        missing: list[str] = []
        for rel_path, meta in sorted(files.items()):
            if not isinstance(meta, dict) or not meta.get("sha256"):
                missing.append(str(rel_path))
                continue
            specs.append(self._file_spec(str(rel_path), meta, self._blob_uri(sess, meta)))
        restored, gone = await self._place_files(handle, specs, on_progress=on_progress)
        return restored, missing + gone

    def _blob_uri(self, sess: dict, meta: dict) -> str:
        """Where a session keeps the content of one of its manifest entries."""
        return self.snapshots.blob_place(
            sess["space_id"],
            int(sess["epoch"]),
            sess["session_id"],
            str(meta["sha256"]),
            nonce=str(meta.get("nonce") or "") or None,
        )

    @staticmethod
    def _file_spec(path: str, meta: dict, uri: str) -> dict:
        """One manifest entry, and where its bytes are, as the backend wants it for placing the file."""
        return {
            "path": path,
            "uri": uri,
            "sha256": str(meta["sha256"]),
            "bytes": int(meta["bytes"]) if meta.get("bytes") is not None else -1,
            "mtime_ns": int(meta.get("mtime_ns") or 0),
            "mode": int(meta.get("mode") or 0o644),
        }

    async def _place_files(
        self, handle: dict, specs: list[dict], *, on_progress: Callable[[], Awaitable[None]] | None = None
    ) -> tuple[list[str], list[str]]:
        """Write stored files into ``/work``, small ones together. Returns ``(placed_paths, missing_paths)``."""
        small_items = [s for s in specs if 0 <= s["bytes"] <= SMALL_FILE_BYTES]
        large_items = [s for s in specs if not 0 <= s["bytes"] <= SMALL_FILE_BYTES]
        restored: list[str] = []
        missing: list[str] = []
        if small_items:
            batch_ok, batch_missing = await self.backend.restore_work_files_batch(
                handle, small_items, snapshots=self.snapshots, on_progress=on_progress
            )
            restored.extend(batch_ok)
            missing.extend(batch_missing)

        for spec in large_items:
            try:
                await self.backend.restore_work_file(
                    handle,
                    spec["path"],
                    uri=spec["uri"],
                    sha256=spec["sha256"],
                    mtime_ns=spec["mtime_ns"],
                    mode=spec["mode"],
                    snapshots=self.snapshots,
                    on_progress=on_progress,
                )
                restored.append(spec["path"])
            except SnapshotMissing:
                missing.append(spec["path"])
        return restored, missing
