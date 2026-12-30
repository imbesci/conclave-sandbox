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
import functools
import hashlib
import io
import json
import logging
import os
import re
import tempfile
import uuid
from pathlib import Path
from urllib.parse import urlparse

from conclave_mcp_kit import ArtifactStore

PREFIX = "sandbox-snapshots"
STREAM_CHUNK = 4 * 1024 * 1024
S3_DELETE_BATCH_SIZE = 1000
_SHA_HEX_RE = re.compile(r"^[0-9a-f]{64}$")
_NONCE_RE = re.compile(r"^[0-9a-f]{12}$")
log = logging.getLogger("conclave.sandbox.snapshots")


@functools.cache
def _s3_client():
    import boto3
    from botocore.config import Config

    return boto3.client("s3", config=Config(max_pool_connections=64))


def _is_s3_missing(exc: Exception) -> bool:
    code = str(getattr(exc, "response", {}).get("Error", {}).get("Code", ""))
    return (
        code in ("404", "NoSuchKey", "NoSuchBucket", "NotFound")
        or type(exc).__name__ in ("NoSuchKey", "NoSuchBucket")
        or "NoSuchKey" in str(exc)
    )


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

    async def copy(
        self, src_uri: str, dst_uri: str, space: str, sha: str, expected_bytes: int | None = None
    ) -> int:
        """Store a verified copy of one object at another address. Raises ``SnapshotMissing`` if it is gone or differs.

        When both source and destination are in the same S3 bucket (and same space/KMS encryption context), uses
        server-side ``copy_object`` to avoid downloading and re-uploading bytes through the MCP server; falls back
        to streaming copy across buckets, on incompatible KMS contexts, or on local storage.
        """
        self._ours(src_uri)
        self._ours(dst_uri)
        want_sha = _normalize_hex(sha)
        src_p, dst_p = urlparse(src_uri), urlparse(dst_uri)
        if src_p.scheme == "s3" and dst_p.scheme == "s3" and src_p.netloc == dst_p.netloc:
            copied = await asyncio.to_thread(
                self._copy_s3_same_bucket, src_p, dst_p, space, want_sha, expected_bytes
            )
            if copied is not None:
                return copied
        with tempfile.TemporaryFile() as tmp:
            await self.load_to_fd(src_uri, sha, tmp.fileno())
            _, total = await self.save_fd(dst_uri, space, tmp.fileno(), expected_sha=sha)
        return total

    @staticmethod
    def _copy_s3_same_bucket(
        src_p, dst_p, space: str, want_sha: str, expected_bytes: int | None
    ) -> int | None:
        client = _s3_client()
        ctx = base64.b64encode(json.dumps({"space_id": space}).encode()).decode()
        src_key = src_p.path.lstrip("/")
        dst_key = dst_p.path.lstrip("/")
        try:
            client.copy_object(
                Bucket=dst_p.netloc,
                Key=dst_key,
                CopySource={"Bucket": src_p.netloc, "Key": src_key},
                ServerSideEncryption="aws:kms",
                SSEKMSEncryptionContext=ctx,
                MetadataDirective="COPY",
            )
        except Exception as exc:
            if _is_s3_missing(exc):
                raise SnapshotMissing(src_p.geturl()) from exc
            log.warning(
                "S3 same-bucket copy_object failed for %s -> %s (%s); falling back to verified streaming copy",
                src_key,
                dst_key,
                exc,
            )
            return None
        try:
            try:
                head = client.head_object(Bucket=dst_p.netloc, Key=dst_key, ChecksumMode="ENABLED")
            except TypeError:
                head = client.head_object(Bucket=dst_p.netloc, Key=dst_key)
        except Exception as exc:  # noqa: BLE001
            log.warning(
                "S3 HEAD verification failed after copy_object for %s (%s); falling back to verified streaming copy",
                dst_key,
                exc,
            )
            return None
        content_len = (head or {}).get("ContentLength")
        if content_len is None or int(content_len) < 0:
            log.warning(
                "S3 HEAD missing ContentLength after copy_object for %s; falling back to verified streaming copy",
                dst_key,
            )
            return None
        actual_len = int(content_len)
        if expected_bytes is not None and actual_len != int(expected_bytes):
            log.warning(
                "S3 copy_object ContentLength mismatch for %s (got %d, expected %d); falling back to verified streaming copy",
                dst_key,
                actual_len,
                int(expected_bytes),
            )
            return None
        hdr_sha_b64 = (head or {}).get("ChecksumSHA256")
        if hdr_sha_b64:
            try:
                got_hex = base64.b64decode(str(hdr_sha_b64)).hex()
            except Exception:  # noqa: BLE001
                got_hex = ""
            if got_hex != want_sha:
                log.warning(
                    "S3 copy_object ChecksumSHA256 mismatch for %s; falling back to verified streaming copy",
                    dst_key,
                )
                return None
        meta_sha = ((head or {}).get("Metadata") or {}).get("sha256")
        if meta_sha and str(meta_sha).removeprefix("sha256:").lower() != want_sha:
            log.warning(
                "S3 copy_object metadata sha256 mismatch for %s; falling back to verified streaming copy",
                dst_key,
            )
            return None
        return actual_len

    async def delete(self, uri: str) -> None:
        """Fine to call for something that was never written."""
        self._ours(uri)
        parsed = urlparse(uri)
        if parsed.scheme == "file":
            path = Path(parsed.path)
            base_dir = Path(urlparse(self.base).path).resolve()
            await asyncio.to_thread(self._delete_local, path, base_dir)
        elif parsed.scheme == "s3":
            await asyncio.to_thread(
                _s3_client().delete_object, Bucket=parsed.netloc, Key=parsed.path.lstrip("/")
            )
        else:
            raise ValueError(f"unsupported snapshot store {self.base}")

    async def delete_many(self, uris: list[str]) -> tuple[list[str], list[tuple[str, Exception]]]:
        """Batch-delete snapshot URIs, returning ``(deleted_uris, [(failed_uri, exc), ...])``.

        For S3, sends ``delete_objects`` requests in batches of up to 1,000 keys per bucket and surfaces any
        per-key errors in ``failed`` so DB records are NEVER dropped for objects that failed to delete.
        """
        if not uris:
            return [], []
        unique: list[str] = []
        seen: set[str] = set()
        deleted: list[str] = []
        failed: list[tuple[str, Exception]] = []
        for uri in uris:
            if uri in seen:
                continue
            seen.add(uri)
            try:
                self._ours(uri)
            except Exception as exc:  # noqa: BLE001
                failed.append((uri, exc))
                continue
            unique.append(uri)

        # If a test monkeypatched ``self.delete`` on this instance, honor it sequentially to preserve hook semantics.
        if "delete" in self.__dict__:
            for uri in unique:
                try:
                    await self.delete(uri)
                except Exception as exc:  # noqa: BLE001
                    failed.append((uri, exc))
                else:
                    deleted.append(uri)
            return deleted, failed

        s3_by_bucket: dict[str, list[tuple[str, str]]] = {}
        other: list[str] = []
        for uri in unique:
            parsed = urlparse(uri)
            if parsed.scheme == "s3":
                s3_by_bucket.setdefault(parsed.netloc, []).append((parsed.path.lstrip("/"), uri))
            else:
                other.append(uri)

        if s3_by_bucket:
            sem = asyncio.Semaphore(16)

            async def _delete_s3_chunk(bucket: str, chunk: list[tuple[str, str]]) -> tuple[list[str], list[tuple[str, Exception]]]:
                async with sem:
                    key_to_uri = {k: u for k, u in chunk}

                    def _call():
                        return _s3_client().delete_objects(
                            Bucket=bucket,
                            Delete={"Objects": [{"Key": k} for k, _ in chunk], "Quiet": False},
                        )

                    try:
                        resp = await asyncio.to_thread(_call)
                    except Exception as exc:  # noqa: BLE001
                        return [], [(u, exc) for _, u in chunk]
                    errors = (resp or {}).get("Errors") or []
                    err_by_key: dict[str, Exception] = {}
                    for err in errors:
                        k = str(err.get("Key") or "")
                        code = str(err.get("Code") or "DeleteError")
                        msg = str(err.get("Message") or code)
                        err_by_key[k] = RuntimeError(f"S3 delete_objects failed ({code}): {msg}")
                    ok_chunk: list[str] = []
                    bad_chunk: list[tuple[str, Exception]] = []
                    for k, u in chunk:
                        if k in err_by_key:
                            bad_chunk.append((u, err_by_key[k]))
                        elif k in key_to_uri:
                            ok_chunk.append(u)
                    return ok_chunk, bad_chunk

            tasks = [
                _delete_s3_chunk(bucket, items[i : i + S3_DELETE_BATCH_SIZE])
                for bucket, items in s3_by_bucket.items()
                for i in range(0, len(items), S3_DELETE_BATCH_SIZE)
            ]
            for ok_chunk, bad_chunk in await asyncio.gather(*tasks):
                deleted.extend(ok_chunk)
                failed.extend(bad_chunk)

        if other:
            sem = asyncio.Semaphore(16)

            async def _delete_one(uri: str) -> tuple[str, Exception | None]:
                async with sem:
                    try:
                        await self.delete(uri)
                        return uri, None
                    except Exception as exc:  # noqa: BLE001
                        return uri, exc

            for uri, exc in await asyncio.gather(*(_delete_one(u) for u in other)):
                if exc is None:
                    deleted.append(uri)
                else:
                    failed.append((uri, exc))

        return deleted, failed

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
        os.lseek(fd, 0, os.SEEK_SET)
        reader = _FdReader(fd, max_bytes=max_bytes)
        ctx = base64.b64encode(json.dumps({"space_id": space}).encode()).decode()
        _s3_client().upload_fileobj(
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
        try:
            obj = _s3_client().get_object(Bucket=parsed.netloc, Key=parsed.path.lstrip("/"))
        except Exception as exc:
            if _is_s3_missing(exc):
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
