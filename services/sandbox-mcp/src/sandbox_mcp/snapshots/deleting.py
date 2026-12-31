from __future__ import annotations

import asyncio
from pathlib import Path
from urllib.parse import urlparse

from sandbox_mcp.snapshots.digests import S3_DELETE_BATCH_SIZE, _s3_client


class BlobDeleting:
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
            except Exception as exc:
                failed.append((uri, exc))
                continue
            unique.append(uri)

        if "delete" in self.__dict__:
            for uri in unique:
                try:
                    await self.delete(uri)
                except Exception as exc:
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

            async def _delete_s3_chunk(
                bucket: str, chunk: list[tuple[str, str]]
            ) -> tuple[list[str], list[tuple[str, Exception]]]:
                async with sem:
                    key_to_uri = {k: u for k, u in chunk}

                    def _call():
                        return _s3_client().delete_objects(
                            Bucket=bucket,
                            Delete={"Objects": [{"Key": k} for k, _ in chunk], "Quiet": False},
                        )

                    try:
                        resp = await asyncio.to_thread(_call)
                    except Exception as exc:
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
                    except Exception as exc:
                        return uri, exc

            for uri, exc in await asyncio.gather(*(_delete_one(u) for u in other)):
                if exc is None:
                    deleted.append(uri)
                else:
                    failed.append((uri, exc))

        return deleted, failed
