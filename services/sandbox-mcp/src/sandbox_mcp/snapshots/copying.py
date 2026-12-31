from __future__ import annotations

import asyncio
import base64
import json
import logging
import tempfile
from urllib.parse import urlparse

from sandbox_mcp.snapshots.digests import SnapshotMissing, _is_s3_missing, _normalize_hex, _s3_client

log = logging.getLogger("conclave.sandbox.snapshots")


class BlobCopying:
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
        except Exception as exc:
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
            except Exception:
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
