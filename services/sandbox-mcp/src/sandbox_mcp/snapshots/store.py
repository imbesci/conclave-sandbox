from __future__ import annotations

import asyncio
import contextlib
import hashlib
import os
import uuid
from pathlib import Path
from urllib.parse import urlparse

from conclave_mcp_kit import ArtifactStore

from sandbox_mcp.snapshots.copying import BlobCopying
from sandbox_mcp.snapshots.deleting import BlobDeleting
from sandbox_mcp.snapshots.digests import (
    _NONCE_RE,
    PREFIX,
    SnapshotChanged,
    SnapshotMissing,
    _is_s3_missing,
    _normalize_hex,
    _s3_client,
)
from sandbox_mcp.snapshots.streaming import BlobStreaming


class SnapshotStore(BlobCopying, BlobDeleting, BlobStreaming, ArtifactStore):
    def __init__(self, base: str | None = None) -> None:
        super().__init__(base)
        env_base = os.environ.get("CONCLAVE_SNAPSHOT_BASE", "").rstrip("/")
        if env_base:
            self.base = env_base
            return
        parsed = urlparse(self.base)
        if parsed.scheme == "s3" and parsed.path.rstrip("/") == "/artifacts":
            self.base = f"s3://{parsed.netloc}/{PREFIX}"
        else:
            self.base = f"{self.base}/{PREFIX}"

    def place(self, space: str, epoch: int, session_id: str) -> str:
        """Legacy tarball address (retained for backwards compatibility)."""
        return f"{self.base}/{space}/e{epoch}/{session_id}/{uuid.uuid4().hex}.tgz"

    def blob_place(
        self, space: str, epoch: int, session_id: str, sha256_hex: str, *, nonce: str | None = None
    ) -> str:
        """Content-addressed blob address scoped strictly to one space, epoch, and session."""
        h = _normalize_hex(sha256_hex)
        if nonce:
            if not _NONCE_RE.match(nonce):
                raise ValueError("invalid blob nonce")
            return f"{self.base}/{space}/e{epoch}/{session_id}/blobs/{h}-{nonce}"
        return f"{self.base}/{space}/e{epoch}/{session_id}/blobs/{h}"

    @staticmethod
    def blob_nonce_from_uri(uri: str) -> str:
        name = urlparse(uri).path.rsplit("/", 1)[-1]
        if "-" in name:
            _, _, suffix = name.partition("-")
            if _NONCE_RE.match(suffix):
                return suffix
        return ""

    async def exists(self, uri: str) -> bool:
        """Verify an object is still present in durable storage before skipping re-upload."""
        self._ours(uri)
        parsed = urlparse(uri)
        if parsed.scheme == "file":
            return await asyncio.to_thread(Path(parsed.path).is_file)
        if parsed.scheme == "s3":

            def _head() -> bool:
                try:
                    _s3_client().head_object(Bucket=parsed.netloc, Key=parsed.path.lstrip("/"))
                    return True
                except Exception as exc:
                    if _is_s3_missing(exc):
                        return False
                    raise

            return await asyncio.to_thread(_head)
        raise ValueError(f"unsupported snapshot store {self.base}")

    async def retire(self, uri: str) -> None:
        """Best-effort S3 safety-net tag when DeleteObject fails on a retired object."""
        self._ours(uri)
        parsed = urlparse(uri)
        if parsed.scheme != "s3":
            return

        await asyncio.to_thread(
            _s3_client().put_object_tagging,
            Bucket=parsed.netloc,
            Key=parsed.path.lstrip("/"),
            Tagging={"TagSet": [{"Key": "conclave-retention", "Value": "retired"}]},
        )

    def manifest_place(self, space: str, epoch: int, session_id: str, seq: int) -> str:
        """Immutable manifest address, known before write so failed/abandoned writes can always be cleaned up."""
        return (
            f"{self.base}/{space}/e{epoch}/{session_id}/manifests/{int(seq):08d}-{uuid.uuid4().hex[:12]}.json"
        )

    async def save(self, uri: str, space: str, data: bytes) -> None:
        """Atomically persist bytes under the isolated snapshot prefix."""
        self._ours(uri)
        parsed = urlparse(uri)
        if parsed.scheme == "file":
            await asyncio.to_thread(self._atomic_write_bytes, Path(parsed.path), data)
        elif parsed.scheme == "s3":
            await self.write(uri, space, data)
        else:
            raise ValueError(f"unsupported snapshot store {self.base}")

    async def save_fd(
        self,
        uri: str,
        space: str,
        fd: int,
        *,
        expected_sha: str | None = None,
        max_bytes: int | None = None,
    ) -> tuple[str, int]:
        """Stream from an open OS file descriptor (starting at offset 0) to durable storage in 4 MB chunks.

        Verifies ``expected_sha`` if provided; removes any partial object and raises ``SnapshotChanged`` on mismatch.
        Returns ``(sha256_hex, bytes_written)``.
        """
        self._ours(uri)
        want = _normalize_hex(expected_sha) if expected_sha else None
        parsed = urlparse(uri)
        if parsed.scheme == "file":
            return await asyncio.to_thread(self._stream_fd_to_file, Path(parsed.path), fd, want, max_bytes)
        if parsed.scheme == "s3":
            sha, total = await asyncio.to_thread(self._stream_fd_to_s3, parsed, space, fd, max_bytes)
            if want and sha != want:
                with contextlib.suppress(Exception):
                    await self.delete(uri)
                raise SnapshotChanged("file changed while uploading")
            return sha, total
        raise ValueError(f"unsupported snapshot store {self.base}")

    async def load(self, uri: str, sha: str) -> bytes:
        """Read bytes from durable storage and verify SHA-256 (accepts ``sha256:<hex>`` or ``<hex>``)."""
        self._ours(uri)
        want = _normalize_hex(sha)
        try:
            data = await self.get(uri)
        except FileNotFoundError as exc:
            raise SnapshotMissing(uri) from exc
        except Exception as exc:
            if type(exc).__name__ in ("NoSuchKey", "NoSuchBucket") or "NoSuchKey" in str(exc):
                raise SnapshotMissing(uri) from exc
            raise
        if hashlib.sha256(data).hexdigest() != want:
            raise SnapshotMissing(uri)
        return data

    async def load_to_fd(self, uri: str, sha: str, dest_fd: int) -> int:
        """Stream a verified blob directly into ``dest_fd`` in 4 MB chunks. Raises ``SnapshotMissing`` on mismatch."""
        self._ours(uri)
        want = _normalize_hex(sha)
        parsed = urlparse(uri)
        if parsed.scheme == "file":
            return await asyncio.to_thread(self._stream_file_to_fd, Path(parsed.path), want, dest_fd)
        if parsed.scheme == "s3":
            return await asyncio.to_thread(self._stream_s3_to_fd, parsed, want, dest_fd)
        raise ValueError(f"unsupported snapshot store {self.base}")
