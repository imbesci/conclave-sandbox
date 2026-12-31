from __future__ import annotations

import asyncio
from dataclasses import dataclass

from sandbox_mcp.backends.base.limits import SMALL_FILE_BYTES
from sandbox_mcp.sessions.save_pass import SavePass
from sandbox_mcp.sessions.save_reports import error_text
from sandbox_mcp.sessions.settings import _S3_CONCURRENCY
from sandbox_mcp.snapshots.digests import new_blob_nonce


@dataclass(frozen=True)
class NewBlob:
    """Content to store once, for all the files (`entries`) that have it."""

    sha: str
    uri: str
    entries: list[dict]

    @property
    def size(self) -> int:
        return int(self.entries[0]["bytes"])


class BlobUploads:
    def _choose_files_to_save(self, save: SavePass, changed: list[dict]) -> None:
        """Take the files that did not change, and then the changed ones, small ones first, up to the limit."""
        save.files = dict(save.scan["unchanged"])
        for path in save.unstable:
            save.keep_known(path)
        limit = self.limits.snapshot_max_bytes
        total_bytes = sum(int(file["bytes"]) for file in save.files.values())
        for entry in sorted(changed, key=lambda e: (int(e["bytes"]), str(e["path"]))):
            if total_bytes + int(entry["bytes"]) > limit:
                save.over_limit[entry["path"]] = f"exceeds {limit // 1_000_000} MB workspace save limit"
                continue
            save.to_store[entry["path"]] = entry
            total_bytes += int(entry["bytes"])

    async def _upload_new_blobs(self, save: SavePass) -> None:
        save.stored_blobs = await self._find_stored_blobs(save)
        blobs = self._new_blobs(save)
        if not blobs:
            return
        await self.store.register_blobs(save.job.session_id, [(b.sha, b.uri, b.size) for b in blobs])
        await self._upload_small_blobs(save, [b for b in blobs if b.size <= SMALL_FILE_BYTES])
        for blob in blobs:
            if blob.size > SMALL_FILE_BYTES:
                await self._upload_large_blob(save, blob)

    async def _find_stored_blobs(self, save: SavePass) -> dict[str, str]:
        """Where the content that was stored before is, by digest. What is no longer there is forgotten."""
        session_id = save.job.session_id
        digests = sorted({entry["sha256"] for entry in save.to_store.values()})
        stored = await self.store.existing_blobs(session_id, digests)
        at_once = asyncio.Semaphore(_S3_CONCURRENCY)

        async def is_there(uri: str) -> bool:
            async with at_once:
                try:
                    return bool(await self.snapshots.exists(uri))
                except Exception:
                    return False

        found = await asyncio.gather(*(is_there(uri) for uri in stored.values()))
        vanished = [uri for uri, present in zip(stored.values(), found, strict=True) if not present]
        if vanished:
            await self.store.invalidate_blobs(session_id, vanished)
        return {sha: uri for (sha, uri), present in zip(stored.items(), found, strict=True) if present}

    def _new_blobs(self, save: SavePass) -> list[NewBlob]:
        by_sha: dict[str, list[dict]] = {}
        for entry in save.to_store.values():
            if entry["sha256"] not in save.stored_blobs:
                by_sha.setdefault(entry["sha256"], []).append(entry)
        info = save.info
        return [
            NewBlob(
                sha,
                self.snapshots.blob_place(
                    info.space_id, info.epoch, save.job.session_id, sha, nonce=new_blob_nonce()
                ),
                entries,
            )
            for sha, entries in by_sha.items()
        ]

    async def _upload_small_blobs(self, save: SavePass, blobs: list[NewBlob]) -> None:
        if not blobs:
            return
        outcomes = await self.backend.upload_work_files_batch(
            save.job.handle,
            [{**blob.entries[0], "sha256": blob.sha, "uri": blob.uri} for blob in blobs],
            max_bytes=self.limits.snapshot_max_file_bytes,
            snapshots=self.snapshots,
            space=save.info.space_id,
            on_progress=save.job.on_progress,
            retry=self._retry,
        )
        uploaded: list[str] = []
        for blob in blobs:
            outcome, detail = outcomes.get(blob.sha, ("unstable", "missing from batch"))
            if outcome == "ok":
                uploaded.append(blob.uri)
                self._note_uploaded(save, blob)
            elif outcome == "unstable":
                self._note_unstable(save, blob)
            else:
                self._note_error(save, blob, detail or "storage error")
        if uploaded:
            await self.store.mark_blobs_uploaded(save.job.session_id, uploaded)

    async def _upload_large_blob(self, save: SavePass, blob: NewBlob) -> None:
        file = blob.entries[0]
        try:
            is_complete = await self._retry(
                lambda: self.backend.upload_work_file(
                    save.job.handle,
                    file["path"],
                    expected_sha=blob.sha,
                    expected_size=blob.size,
                    expected_mtime_ns=int(file["mtime_ns"]),
                    max_bytes=self.limits.snapshot_max_file_bytes,
                    snapshots=self.snapshots,
                    uri=blob.uri,
                    space=save.info.space_id,
                    on_progress=save.job.on_progress,
                )
            )
        except Exception as exc:
            self._note_error(save, blob, error_text(exc))
            return
        if not is_complete:
            self._note_unstable(save, blob)
            return
        await self.store.mark_blob_uploaded(save.job.session_id, blob.uri)
        self._note_uploaded(save, blob)

    @staticmethod
    def _note_uploaded(save: SavePass, blob: NewBlob) -> None:
        save.stored_blobs[blob.sha] = blob.uri
        save.uploaded_blobs += 1

    @staticmethod
    def _note_unstable(save: SavePass, blob: NewBlob) -> None:
        for entry in blob.entries:
            save.unstable.add(entry["path"])
            save.keep_known(entry["path"])

    @staticmethod
    def _note_error(save: SavePass, blob: NewBlob, error: str) -> None:
        for entry in blob.entries:
            save.storage_errors[entry["path"]] = error
            save.keep_known(entry["path"])

    def _add_stored_files(self, save: SavePass) -> None:
        for path, entry in save.to_store.items():
            uri = save.stored_blobs.get(entry["sha256"])
            if path in save.storage_errors or path in save.unstable or uri is None:
                continue
            file = {
                "sha256": entry["sha256"],
                "bytes": int(entry["bytes"]),
                "mtime_ns": int(entry["mtime_ns"]),
                "mode": int(entry["mode"]),
            }
            nonce = self.snapshots.blob_nonce_from_uri(uri)
            save.files[path] = {**file, "nonce": nonce} if nonce else file
