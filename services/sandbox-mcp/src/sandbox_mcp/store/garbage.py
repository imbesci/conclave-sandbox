from __future__ import annotations

from sandbox_mcp.store.models import GcBlob, GcManifest


class GarbageCollection:
    async def session_objects(self, session_id: str) -> list[str]:
        """Every blob, manifest, and legacy snapshot URI still tracked for this session."""
        objects = await self.all(
            "select uri from sandbox_object where session_id = %s order by kind = 'blob', created_at",
            session_id,
        )
        sess = await self.one(
            "select snapshot_uri, snapshot_pending from sandbox_session where session_id = %s", session_id
        )
        seen: list[str] = []
        known: set[str] = set()
        for row in objects:
            u = row.get("uri")
            if u and u not in known:
                known.add(u)
                seen.append(u)
        if sess:
            for col in ("snapshot_uri", "snapshot_pending"):
                u = sess.get(col)
                if u and u not in known:
                    known.add(u)
                    seen.append(u)
        return seen

    async def delete_session_object(self, session_id: str, uri: str) -> None:
        """Drop DB tracking for one storage object ONLY after the object itself has been deleted."""
        await self.delete_session_objects(session_id, [uri])

    async def delete_session_objects(self, session_id: str, uris: list[str]) -> None:
        """Drop DB tracking for a batch of storage objects ONLY after storage deletion succeeded."""
        if not uris:
            return
        unique = list(dict.fromkeys(uris))
        async with self.tx() as conn:
            await conn.execute(
                "delete from sandbox_object where session_id = %s and uri = any(%s)",
                (session_id, unique),
            )
            await conn.execute(
                """update sandbox_session set
                     snapshot_uri = case when snapshot_uri = any(%s) then null else snapshot_uri end,
                     snapshot_pending = case when snapshot_pending = any(%s) then null else snapshot_pending end
                   where session_id = %s and state = 'closing'""",
                (unique, unique, session_id),
            )

    async def claim_gc_blobs(self, grace_seconds: float, limit: int = 200) -> list[GcBlob]:
        """Unreferenced or uncommitted blobs past ``grace_seconds``: marked ``uploaded=false`` first so no save reuses them."""
        async with self.tx() as conn:
            rows = await (
                await conn.execute(
                    """update sandbox_object b set uploaded = false
                       from sandbox_session s
                       where b.session_id = s.session_id
                         and b.kind = 'blob'
                         and (b.last_ref_seq = 0 or b.last_ref_seq < s.save_seq)
                         and b.last_used_at < now() - make_interval(secs => %s)
                         and s.state not in ('starting', 'saving')
                         and not exists (
                           select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now()
                         )
                         and b.ctid in (
                           select b2.ctid from sandbox_object b2 join sandbox_session s2 using (session_id)
                           where b2.kind = 'blob'
                             and (b2.last_ref_seq = 0 or b2.last_ref_seq < s2.save_seq)
                             and b2.last_used_at < now() - make_interval(secs => %s)
                             and s2.state not in ('starting', 'saving')
                             and not exists (
                               select 1 from sandbox_lease l where l.session_id = s2.session_id and l.expires_at > now()
                             )
                           limit %s
                         )
                       returning b.session_id, b.sha256, b.uri""",
                    (grace_seconds, grace_seconds, limit),
                )
            ).fetchall()
            return [
                GcBlob(session_id=str(r["session_id"]), sha256=str(r["sha256"]), uri=str(r["uri"]))
                for r in rows
            ]

    async def delete_blob_record(self, session_id: str, uri: str) -> None:
        await self.one(
            "delete from sandbox_object where session_id = %s and uri = %s and kind = 'blob' and not uploaded",
            session_id,
            uri,
        )

    async def delete_blob_records(self, items: list[tuple[str, str]]) -> None:
        if not items:
            return
        async with self.tx() as conn, conn.cursor() as cur:
            await cur.executemany(
                "delete from sandbox_object where session_id = %s and uri = %s and kind = 'blob' and not uploaded",
                items,
            )

    async def gc_manifests(self, grace_seconds: float, limit: int = 200) -> list[GcManifest]:
        rows = await self.all(
            """select m.session_id, m.uri from sandbox_object m
               join sandbox_session s using (session_id)
               where m.kind = 'manifest'
                 and m.uri <> coalesce(s.snapshot_uri, '')
                 and m.created_at < now() - make_interval(secs => %s)
                 and s.state not in ('starting', 'saving')
                 and not exists (
                   select 1 from sandbox_lease l where l.session_id = s.session_id and l.expires_at > now()
                 )
               order by m.created_at limit %s""",
            grace_seconds,
            limit,
        )
        return [GcManifest(session_id=str(r["session_id"]), uri=str(r["uri"])) for r in rows]

    async def delete_manifest_record(self, session_id: str, uri: str) -> None:
        await self.one(
            "delete from sandbox_object where session_id = %s and uri = %s and kind = 'manifest'",
            session_id,
            uri,
        )

    async def delete_manifest_records(self, items: list[tuple[str, str]]) -> None:
        if not items:
            return
        async with self.tx() as conn, conn.cursor() as cur:
            await cur.executemany(
                "delete from sandbox_object where session_id = %s and uri = %s and kind = 'manifest'",
                items,
            )
