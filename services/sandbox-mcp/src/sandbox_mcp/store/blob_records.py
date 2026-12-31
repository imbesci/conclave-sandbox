from __future__ import annotations


class BlobRecords:
    async def register_blob(self, session_id: str, sha256: str, uri: str, size: int) -> None:
        await self.one(
            """insert into sandbox_object (session_id, uri, kind, sha256, bytes, uploaded, last_ref_seq, last_used_at)
               values (%s, %s, 'blob', %s, %s, false, 0, now())
               on conflict (session_id, uri) do update set last_used_at = now(), bytes = excluded.bytes""",
            session_id,
            uri,
            sha256,
            int(size),
        )

    async def register_blobs(self, session_id: str, blobs: list[tuple[str, str, int]]) -> None:
        """Batch-register ``[(sha256, uri, size), ...]`` in one transaction before uploading."""
        if not blobs:
            return
        async with self.tx() as conn, conn.cursor() as cur:
            await cur.executemany(
                """insert into sandbox_object (session_id, uri, kind, sha256, bytes, uploaded, last_ref_seq, last_used_at)
                   values (%s, %s, 'blob', %s, %s, false, 0, now())
                   on conflict (session_id, uri) do update set last_used_at = now(), bytes = excluded.bytes""",
                [(session_id, uri, sha, int(size)) for sha, uri, size in blobs],
            )

    async def mark_blob_uploaded(self, session_id: str, uri: str) -> None:
        await self.one(
            """update sandbox_object set uploaded = true, last_used_at = now()
               where session_id = %s and uri = %s and kind = 'blob'""",
            session_id,
            uri,
        )

    async def mark_blobs_uploaded(self, session_id: str, uris: list[str]) -> None:
        if not uris:
            return
        await self.one(
            """update sandbox_object set uploaded = true, last_used_at = now()
               where session_id = %s and uri = any(%s) and kind = 'blob'""",
            session_id,
            list(set(uris)),
        )

    async def invalidate_blob(self, session_id: str, uri: str) -> None:
        """Mark a vanished storage object not uploaded so it will be re-uploaded and GC'd."""
        await self.one(
            "update sandbox_object set uploaded = false where session_id = %s and uri = %s and kind = 'blob'",
            session_id,
            uri,
        )

    async def invalidate_blobs(self, session_id: str, uris: list[str]) -> None:
        if not uris:
            return
        await self.one(
            "update sandbox_object set uploaded = false where session_id = %s and uri = any(%s) and kind = 'blob'",
            session_id,
            list(set(uris)),
        )

    async def existing_blobs(self, session_id: str, shas: list[str]) -> dict[str, str]:
        """Map ``sha256 -> uri`` for blobs durably uploaded for this session, touching ``last_used_at``."""
        if not shas:
            return {}
        rows = await self.all(
            """update sandbox_object set last_used_at = now()
               where session_id = %s and kind = 'blob' and sha256 = any(%s) and uploaded
               returning sha256, uri, last_ref_seq, created_at""",
            session_id,
            list(set(shas)),
        )
        rows.sort(key=lambda r: (int(r.get("last_ref_seq") or 0), r.get("created_at")))
        return {r["sha256"]: r["uri"] for r in rows}

    async def register_manifest(self, session_id: str, uri: str, save_seq: int) -> None:
        await self.one(
            """insert into sandbox_object (session_id, uri, kind, save_seq) values (%s, %s, 'manifest', %s)
               on conflict (session_id, uri) do nothing""",
            session_id,
            uri,
            int(save_seq),
        )
