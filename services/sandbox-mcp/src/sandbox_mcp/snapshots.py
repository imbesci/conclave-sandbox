"""Where the files of a session wait while it isn't running.

They sit in the artifact storage under a prefix of their own, and only this service may read or delete there. They are
not artifacts: no row in core, no listing, no download. The only way back is into a clean sandbox of the same session.
"""

from __future__ import annotations

import asyncio
import hashlib
import os
import uuid
from pathlib import Path
from urllib.parse import urlparse

from conclave_mcp_kit import ArtifactStore

PREFIX = "sandbox-snapshots"


class SnapshotMissing(Exception):
    """The files are gone or are not the ones that were saved."""


def digest(data: bytes) -> str:
    return "sha256:" + hashlib.sha256(data).hexdigest()


class SnapshotStore(ArtifactStore):
    def __init__(self, base: str | None = None) -> None:
        super().__init__(base)
        self.base = os.environ.get("CONCLAVE_SNAPSHOT_BASE", "").rstrip("/") or f"{self.base}/{PREFIX}"

    def place(self, space: str, epoch: int, session_id: str) -> str:
        """The address of the next snapshot, known before it is written so that it can always be cleaned up."""
        return f"{self.base}/{space}/e{epoch}/{session_id}/{uuid.uuid4().hex}.tgz"

    async def save(self, uri: str, space: str, data: bytes) -> None:
        await self.write(uri, space, data)

    async def load(self, uri: str, sha: str) -> bytes:
        self._ours(uri)
        try:
            data = await self.get(uri)
        except FileNotFoundError as exc:
            raise SnapshotMissing(uri) from exc
        except Exception as exc:
            if type(exc).__name__ in ("NoSuchKey", "NoSuchBucket"):
                raise SnapshotMissing(uri) from exc
            raise
        if digest(data) != sha:
            raise SnapshotMissing(uri)
        return data

    async def delete(self, uri: str) -> None:
        """Fine to call for something that was never written."""
        self._ours(uri)
        parsed = urlparse(uri)
        if parsed.scheme == "file":
            path = Path(parsed.path)
            await asyncio.to_thread(path.unlink, True)
            for folder in list(path.parents)[:3]:
                try:
                    folder.rmdir()
                except OSError:
                    break
        elif parsed.scheme == "s3":
            import boto3

            await asyncio.to_thread(
                boto3.client("s3").delete_object, Bucket=parsed.netloc, Key=parsed.path.lstrip("/")
            )
        else:
            raise ValueError(f"unsupported snapshot store {self.base}")

    def _ours(self, uri: str) -> None:
        if not uri.startswith(self.base + "/") or "/../" in uri:
            raise ValueError("not a snapshot")
