from __future__ import annotations

from sandbox_mcp.store.states import OPEN


class InputRecords:
    async def add_labels(self, session_id: str, label_ids: list[int]) -> list[int]:
        """Before anything goes in. Returns everything that ever entered, or nothing if the session is no longer open."""
        async with self.tx() as conn:
            row = await (
                await conn.execute(
                    """update sandbox_session
                       set label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l)
                       where session_id = %s and state = any(%s) returning label_ids, sandbox_id""",
                    (list(label_ids), session_id, list(OPEN)),
                )
            ).fetchone()
            if not row:
                raise LookupError(session_id)
            await conn.execute(
                """update sandbox set label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l)
                   where sandbox_id = %s""",
                (row["label_ids"], row["sandbox_id"]),
            )
            return list(row["label_ids"])

    async def add_input(
        self, session_id: str, artifact_id: str, name: str, path: str, label_ids: list[int]
    ) -> None:
        await self.one(
            """insert into sandbox_input (session_id, artifact_id, name, path, label_ids) values (%s, %s, %s, %s, %s)
               on conflict (session_id, artifact_id) do update set path = excluded.path""",
            session_id,
            artifact_id,
            name[:300],
            path[:500],
            sorted(set(label_ids)),
        )

    async def copy_inputs(self, from_session_id: str, to_session_id: str) -> None:
        """Whatever was loaded into one session now counts as loaded into the other. What it has already stays as it is."""
        await self.one(
            """insert into sandbox_input (session_id, artifact_id, name, path, label_ids)
               select %s, artifact_id, name, path, label_ids from sandbox_input where session_id = %s
               on conflict (session_id, artifact_id) do nothing""",
            to_session_id,
            from_session_id,
        )

    async def set_seed(self, session_id: str, parent_session_id: str, seed_seq: int) -> None:
        await self.one(
            "update sandbox_session set parent_session_id = %s, seed_seq = %s where session_id = %s",
            parent_session_id,
            seed_seq,
            session_id,
        )

    async def unrecorded(self, session_id: str, root_task_id: str) -> tuple[list[int], list[dict], int]:
        """What entered the session that core has no record of for this task tree: labels, inputs, and the last notice seen."""
        labels, inputs, notice_seen, _, _ = await self.unrecorded_with_state(session_id, root_task_id)
        return labels, inputs, notice_seen

    async def unrecorded_with_state(
        self, session_id: str, root_task_id: str
    ) -> tuple[list[int], list[dict], int, str, list[int]]:
        """Like ``unrecorded``, also returning current session ``(state, all_label_ids)`` in the same transaction."""
        async with self.tx() as conn:
            seen = await (
                await conn.execute(
                    """insert into sandbox_session_task (session_id, root_task_id)
                       select session_id, %s from sandbox_session where session_id = %s
                       on conflict (session_id, root_task_id) do update set root_task_id = excluded.root_task_id
                       returning *""",
                    (root_task_id, session_id),
                )
            ).fetchone()
            if not seen:
                raise LookupError(session_id)
            sess_row = await (
                await conn.execute(
                    "select state, label_ids from sandbox_session where session_id = %s", (session_id,)
                )
            ).fetchone()
            if not sess_row:
                raise LookupError(session_id)
            all_labels = list(sess_row["label_ids"] or [])
            seen_labels = set(seen["label_ids"] or [])
            missing_labels = sorted(l for l in all_labels if l not in seen_labels)
            inputs = await (
                await conn.execute(
                    "select * from sandbox_input where session_id = %s and artifact_id <> all(%s) order by at",
                    (session_id, seen["inputs"]),
                )
            ).fetchall()
            return missing_labels, inputs, int(seen["notice_seen"]), str(sess_row["state"]), all_labels

    async def recorded(
        self, session_id: str, root_task_id: str, labels: list[int], inputs: list[str]
    ) -> None:
        await self.one(
            """update sandbox_session_task set
                 label_ids = array(select distinct l from unnest(label_ids || %s::int[]) as l order by l),
                 inputs = array(select distinct i from unnest(inputs || %s::text[]) as i)
               where session_id = %s and root_task_id = %s""",
            labels,
            inputs,
            session_id,
            root_task_id,
        )

    async def notice_seen(self, session_id: str, root_task_id: str, seq: int) -> None:
        await self.one(
            "update sandbox_session_task set notice_seen = greatest(notice_seen, %s) where session_id = %s and root_task_id = %s",
            seq,
            session_id,
            root_task_id,
        )

    async def set_notice(self, session_id: str, text: str) -> None:
        """Something was lost: every question that uses the session from now on is told, once."""
        await self.one(
            "update sandbox_session set notice = %s, notice_seq = notice_seq + 1 where session_id = %s",
            text,
            session_id,
        )
