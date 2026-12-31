from __future__ import annotations

import json

from sandbox_mcp.store.models import SaveInfo
from sandbox_mcp.store.states import HOLDS_SANDBOX


class SaveRecords:
    async def save_failed(
        self,
        session_id: str,
        holder: str,
        *,
        error: str = "",
        unsaved: list[str] | None = None,
        state: str = "failed",
    ) -> int:
        """Back to idle to keep the sandbox alive until storage recovers or hard limits expire."""
        row = await self.one(
            """update sandbox_session set state = 'idle', save_failures = save_failures + 1,
                 switch_by = null, switch_until = null,
                 save_state = %s, save_error = %s,
                 unsaved_files = case when %s::text[] is null then unsaved_files else %s::text[] end
               where session_id = %s and state = 'saving' and switch_by = %s returning save_failures""",
            state,
            error[:500],
            list(unsaved) if unsaved is not None else None,
            list(unsaved[:100]) if unsaved is not None else None,
            session_id,
            holder,
        )
        return row["save_failures"] if row else 0

    async def save_info(
        self,
        session_id: str,
        *,
        exclude_lease_id: str | None = None,
        check_other_leases: bool = False,
    ) -> SaveInfo | None:
        if check_other_leases:
            row = await self.one(
                """select s.session_id, s.space_id, s.epoch, s.state, s.sandbox_id, s.background, s.has_jobs,
                          s.save_seq, s.save_state, s.save_error, s.unsaved_files, s.snapshot_uri, s.snapshot_sha,
                          s.snapshot_bytes, s.snapshot_files, s.snapshot_manifest,
                          coalesce(w.workspace_mark, '') as workspace_mark,
                          exists (
                            select 1 from sandbox_lease l
                            where l.session_id = s.session_id and l.expires_at > now() and l.kind <> 'saved'
                              and (%s::text is null or l.lease_id <> %s)
                          ) as other_active_leases
                   from sandbox_session s
                   left join sandbox_worker w on w.sandbox_id = s.sandbox_id
                   where s.session_id = %s""",
                exclude_lease_id,
                exclude_lease_id,
                session_id,
            )
        else:
            row = await self.one(
                """select s.session_id, s.space_id, s.epoch, s.state, s.sandbox_id, s.background, s.has_jobs,
                          s.save_seq, s.save_state, s.save_error, s.unsaved_files, s.snapshot_uri, s.snapshot_sha,
                          s.snapshot_bytes, s.snapshot_files, s.snapshot_manifest,
                          coalesce(w.workspace_mark, '') as workspace_mark
                   from sandbox_session s
                   left join sandbox_worker w on w.sandbox_id = s.sandbox_id
                   where s.session_id = %s""",
                session_id,
            )
        if not row:
            return None
        raw_manifest = row["snapshot_manifest"] or {}
        manifest = json.loads(raw_manifest) if isinstance(raw_manifest, str) else dict(raw_manifest)
        return SaveInfo(
            session_id=str(row["session_id"]),
            space_id=str(row["space_id"]),
            epoch=int(row["epoch"]),
            state=str(row["state"]),
            sandbox_id=str(row["sandbox_id"]) if row["sandbox_id"] is not None else None,
            background=bool(row["background"]),
            has_jobs=bool(row["has_jobs"]),
            save_seq=int(row["save_seq"] or 0),
            save_state=str(row["save_state"] or "none"),
            save_error=str(row["save_error"] or ""),
            unsaved_files=list(row["unsaved_files"] or []),
            snapshot_uri=str(row["snapshot_uri"]) if row["snapshot_uri"] is not None else None,
            snapshot_sha=str(row["snapshot_sha"]) if row["snapshot_sha"] is not None else None,
            snapshot_bytes=int(row["snapshot_bytes"] or 0),
            snapshot_files=int(row["snapshot_files"] or 0),
            snapshot_manifest=manifest,
            workspace_mark=str(row["workspace_mark"] or ""),
            other_active_leases=bool(row.get("other_active_leases", False)),
        )

    async def other_active_leases(self, session_id: str, exclude_lease_id: str | None = None) -> bool:
        """Whether another live tool call may be writing in this session right now. Copying its saved files isn't."""
        row = await self.one(
            """select exists (
                 select 1 from sandbox_lease
                 where session_id = %s and expires_at > now() and kind <> 'saved'
                   and (%s::text is null or lease_id <> %s)
               ) as busy""",
            session_id,
            exclude_lease_id,
            exclude_lease_id,
        )
        return bool(row and row["busy"])

    async def commit_save(
        self,
        session_id: str,
        sandbox_id: str,
        expected_seq: int,
        *,
        manifest_uri: str,
        manifest_sha: str,
        manifest_files: dict[str, dict],
        total_bytes: int,
        unsaved_files: list[str],
        save_state: str,
        save_error: str,
        referenced_uris: list[str],
    ) -> tuple[str, int]:
        """Atomically switch the session's live manifest pointer if ``save_seq`` and ``sandbox_id`` still match.

        Returns ``("ok", new_seq)``, ``("conflict", current_seq)``, or ``("moved", 0)``.
        """
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    "select state, sandbox_id, save_seq from sandbox_session where session_id = %s for update",
                    (session_id,),
                )
            ).fetchone()
            if not row or row["state"] not in HOLDS_SANDBOX or row["sandbox_id"] != sandbox_id:
                return "moved", 0
            cur_seq = int(row["save_seq"])
            if cur_seq != int(expected_seq):
                return "conflict", cur_seq
            new_seq = cur_seq + 1
            await conn.execute(
                """update sandbox_session set
                     save_seq = %s, save_state = %s, save_error = %s, unsaved_files = %s,
                     snapshot_uri = %s, snapshot_sha = %s, snapshot_bytes = %s, snapshot_files = %s,
                     snapshot_left_out = %s, snapshot_manifest = %s::jsonb, snapshot_at = now(),
                     save_failures = 0
                   where session_id = %s""",
                (
                    new_seq,
                    save_state,
                    save_error[:500],
                    list(unsaved_files[:100]),
                    manifest_uri,
                    manifest_sha,
                    int(total_bytes),
                    len(manifest_files),
                    list(unsaved_files[:100]),
                    json.dumps(manifest_files),
                    session_id,
                ),
            )
            if referenced_uris:
                await conn.execute(
                    """update sandbox_object set last_ref_seq = %s, last_used_at = now()
                       where session_id = %s and kind = 'blob' and uri = any(%s)""",
                    (new_seq, session_id, list(set(referenced_uris))),
                )
            return "ok", new_seq

    async def clear_broken_snapshot(self, session_id: str) -> None:
        """Clear an unrecoverable snapshot pointer so future restores start cleanly."""
        await self.one(
            """update sandbox_session set
                 snapshot_uri = null, snapshot_sha = null, snapshot_bytes = 0, snapshot_files = 0,
                 snapshot_manifest = '{}'::jsonb, snapshot_left_out = '{}',
                 save_state = 'none', save_error = '', unsaved_files = '{}'
               where session_id = %s""",
            session_id,
        )

    async def record_save_failure(
        self, session_id: str, sandbox_id: str, error: str, unsaved_files: list[str]
    ) -> None:
        await self.one(
            """update sandbox_session set
                 save_state = 'failed', save_error = %s, unsaved_files = %s, save_failures = save_failures + 1
               where session_id = %s and sandbox_id = %s and state = any(%s)""",
            error[:500],
            list(unsaved_files[:100]),
            session_id,
            sandbox_id,
            list(HOLDS_SANDBOX),
        )
