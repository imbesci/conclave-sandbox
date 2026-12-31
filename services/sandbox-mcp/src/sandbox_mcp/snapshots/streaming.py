from __future__ import annotations

import base64
import contextlib
import hashlib
import json
import os
import uuid
from pathlib import Path

from sandbox_mcp.snapshots.digests import (
    STREAM_CHUNK,
    SnapshotChanged,
    SnapshotMissing,
    _FdReader,
    _is_s3_missing,
    _s3_client,
)


class BlobStreaming:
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
    def _stream_fd_to_file(
        path: Path, fd: int, expected_sha: str | None, max_bytes: int | None
    ) -> tuple[str, int]:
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
