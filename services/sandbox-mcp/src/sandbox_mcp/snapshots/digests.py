"""Durable storage for session working files: content-addressed blobs and immutable save manifests.

Objects sit under a dedicated prefix of their own, and only this service may read, write, or delete there. They are
never artifacts: no row in core, no listing, no download. The only way back is into a clean sandbox of the same
session (matching space, epoch, session ID, and SHA-256). A subagent that needs its lead's files gets copies under its
own session, so that either can be deleted without touching the other.
"""

from __future__ import annotations

import functools
import hashlib
import io
import logging
import os
import re
import uuid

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
