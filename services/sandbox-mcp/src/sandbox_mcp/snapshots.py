"""Durable storage for session working files: content-addressed blobs and immutable save manifests.

Objects sit under a dedicated prefix of their own, and only this service may read, write, or delete there. They are
never artifacts: no row in core, no listing, no download. The only way back is into a clean sandbox of the same
session (matching space, epoch, session ID, and SHA-256). A subagent that needs its lead's files gets copies under its
own session, so that either can be deleted without touching the other.
"""

from __future__ import annotations

import asyncio
import base64
import contextlib
import hashlib
import io
import json
import os
import re
import tempfile
import uuid
from pathlib import Path
from urllib.parse import urlparse

from conclave_mcp_kit import ArtifactStore

PREFIX = "sandbox-snapshots"
STREAM_CHUNK = 4 * 1024 * 1024
_SHA_HEX_RE = re.compile(r"^[0-9a-f]{64}$")
_NONCE_RE = re.compile(r"^[0-9a-f]{12}$")


def new_blob_nonce() -> str:
    """Unique per-upload suffix so GC of an older blob copy never collides with a concurrent re-upload."""
    return uuid.uuid4().hex[:12]


class SnapshotMissing(Exception):
    """The files are gone or do not match the committed SHA-256."""


class SnapshotChanged(Exception):
    """A file changed while it was being streamed into storage."""


def digest(data: bytes) -> str:
    return "sha256:" + hashlib.sha256(data).hexdigest()


def _normalize_hex(sha: str) -> str:
    h = sha.removeprefix("sha256:")
    if not _SHA_HEX_RE.match(h):
        raise ValueError("invalid sha256")
    return h


class _FdReader(io.RawIOBase):
    """Non-closing file-like wrapper over an open OS file descriptor that hashes as it streams."""

    def __init__(self, fd: int, max_bytes: int | None = None) -> None:
        self._fd = fd
        self._max = max_bytes
        self.hasher = hashlib.sha256()
        self.total = 0

    def readable(self) -> bool:
        return True

    def read(self, size: int = -1) -> bytes:
        n = STREAM_CHUNK if size is None or size < 0 else min(size, STREAM_CHUNK)
        chunk = os.read(self._fd, n)
        if not chunk:
            return b""
        self.total += len(chunk)
        if self._max is not None and self.total > self._max:
            raise SnapshotChanged("file grew past size limit while saving")
        self.hasher.update(chunk)
        return chunk


class SnapshotStore(ArtifactStore):
    def __init__(self, base: str | None = None) -> None:
        super().__init__(base)
        env_base = os.environ.get("CONCLAVE_SNAPSHOT_BASE", "").rstrip("/")
        if env_base:
            self.base = env_base
            return
        # On S3 with the standard s3://<bucket>/artifacts base, place snapshots at sibling
        # s3://<bucket>/sandbox-snapshots so an optional artifacts/ expiration rule can never touch them.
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
            import boto3

            def _head() -> bool:
                try:
                    boto3.client("s3").head_object(Bucket=parsed.netloc, Key=parsed.path.lstrip("/"))
                    return True
                except Exception as exc:
                    code = str(getattr(exc, "response", {}).get("Error", {}).get("Code", ""))
                    if code in ("404", "NoSuchKey", "NotFound") or type(exc).__name__ in ("NoSuchKey", "NoSuchBucket"):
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
        import boto3

        await asyncio.to_thread(
            boto3.client("s3").put_object_tagging,
            Bucket=parsed.netloc,
            Key=parsed.path.lstrip("/"),
            Tagging={"TagSet": [{"Key": "conclave-retention", "Value": "retired"}]},
        )

    def manifest_place(self, space: str, epoch: int, session_id: str, seq: int) -> str:
        """Immutable manifest address, known before write so failed/abandoned writes can always be cleaned up."""
        return f"{self.base}/{space}/e{epoch}/{session_id}/manifests/{int(seq):08d}-{uuid.uuid4().hex[:12]}.json"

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

    async def copy(self, src_uri: str, dst_uri: str, space: str, sha: str) -> int:
        """Store a verified copy of one object at another address. Raises ``SnapshotMissing`` if it is gone or differs."""
        with tempfile.TemporaryFile() as tmp:
            await self.load_to_fd(src_uri, sha, tmp.fileno())
            _, total = await self.save_fd(dst_uri, space, tmp.fileno(), expected_sha=sha)
        return total

    async def delete(self, uri: str) -> None:
        """Fine to call for something that was never written."""
        self._ours(uri)
        parsed = urlparse(uri)
        if parsed.scheme == "file":
            path = Path(parsed.path)
            base_dir = Path(urlparse(self.base).path).resolve()
            await asyncio.to_thread(self._delete_local, path, base_dir)
        elif parsed.scheme == "s3":
            import boto3

            await asyncio.to_thread(
                boto3.client("s3").delete_object, Bucket=parsed.netloc, Key=parsed.path.lstrip("/")
            )
        else:
            raise ValueError(f"unsupported snapshot store {self.base}")

    @staticmethod
    def _atomic_write_bytes(path: Path, data: bytes) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.parent / f".tmp-{uuid.uuid4().hex}"
        try:
            with open(tmp, "wb") as f:
                f.write(data)
            os.replace(tmp, path)
        except Exception:
            with contextlib.suppress(OSError):
                tmp.unlink()
            raise

    @staticmethod
    def _stream_fd_to_file(path: Path, fd: int, expected_sha: str | None, max_bytes: int | None) -> tuple[str, int]:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.parent / f".tmp-{uuid.uuid4().hex}"
        os.lseek(fd, 0, os.SEEK_SET)
        h = hashlib.sha256()
        total = 0
        try:
            with open(tmp, "wb") as out:
                while True:
                    chunk = os.read(fd, STREAM_CHUNK)
                    if not chunk:
                        break
                    total += len(chunk)
                    if max_bytes is not None and total > max_bytes:
                        raise SnapshotChanged("file grew past size limit while saving")
                    h.update(chunk)
                    out.write(chunk)
            got = h.hexdigest()
            if expected_sha and got != expected_sha:
                raise SnapshotChanged("file changed while saving")
            os.replace(tmp, path)
            return got, total
        except Exception:
            with contextlib.suppress(OSError):
                tmp.unlink()
            raise

    @staticmethod
    def _stream_fd_to_s3(parsed, space: str, fd: int, max_bytes: int | None) -> tuple[str, int]:
        import boto3

        os.lseek(fd, 0, os.SEEK_SET)
        reader = _FdReader(fd, max_bytes=max_bytes)
        ctx = base64.b64encode(json.dumps({"space_id": space}).encode()).decode()
        boto3.client("s3").upload_fileobj(
            reader,
            parsed.netloc,
            parsed.path.lstrip("/"),
            ExtraArgs={"ServerSideEncryption": "aws:kms", "SSEKMSEncryptionContext": ctx},
        )
        return reader.hasher.hexdigest(), reader.total

    @staticmethod
    def _stream_file_to_fd(path: Path, expected_sha: str, dest_fd: int) -> int:
        if not path.is_file():
            raise SnapshotMissing(str(path))
        h = hashlib.sha256()
        total = 0
        try:
            with open(path, "rb") as src:
                while True:
                    chunk = src.read(STREAM_CHUNK)
                    if not chunk:
                        break
                    h.update(chunk)
                    mv = memoryview(chunk)
                    written = 0
                    while written < len(chunk):
                        written += os.write(dest_fd, mv[written:])
                    total += len(chunk)
        except FileNotFoundError as exc:
            raise SnapshotMissing(str(path)) from exc
        if h.hexdigest() != expected_sha:
            raise SnapshotMissing(str(path))
        return total

    @staticmethod
    def _stream_s3_to_fd(parsed, expected_sha: str, dest_fd: int) -> int:
        import boto3

        try:
            obj = boto3.client("s3").get_object(Bucket=parsed.netloc, Key=parsed.path.lstrip("/"))
        except Exception as exc:
            if type(exc).__name__ in ("NoSuchKey", "NoSuchBucket") or "NoSuchKey" in str(exc):
                raise SnapshotMissing(parsed.geturl()) from exc
            raise
        body = obj["Body"]
        h = hashlib.sha256()
        total = 0
        try:
            while True:
                chunk = body.read(STREAM_CHUNK)
                if not chunk:
                    break
                h.update(chunk)
                mv = memoryview(chunk)
                written = 0
                while written < len(chunk):
                    written += os.write(dest_fd, mv[written:])
                total += len(chunk)
        finally:
            with contextlib.suppress(Exception):
                body.close()
        if h.hexdigest() != expected_sha:
            raise SnapshotMissing(parsed.geturl())
        return total

    @staticmethod
    def _delete_local(path: Path, base_dir: Path) -> None:
        path.unlink(missing_ok=True)
        for folder in list(path.parents)[:4]:
            try:
                if folder.resolve() == base_dir:
                    break
                folder.rmdir()
            except OSError:
                break

    def _ours(self, uri: str) -> None:
        if not uri.startswith(self.base + "/") or "/../" in uri or "\x00" in uri:
            raise ValueError("not a snapshot")
