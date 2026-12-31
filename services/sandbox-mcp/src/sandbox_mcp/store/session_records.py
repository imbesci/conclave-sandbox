from __future__ import annotations

from sandbox_mcp.store.ids import new_id
from sandbox_mcp.store.states import OPEN


class SessionRecords:
    async def open_session(self, scope: dict, template: str = "python") -> dict:
        """The scope's session, made now if there is none. ``opened`` in the answer says whether it was."""
        kind = scope.get("session_kind") or ("run" if scope["background"] else "conversation")
        owner = scope.get("owner_task_id") or (scope["root_task_id"] if kind == "run" else None)
        opener = owner or scope["root_task_id"]
        async with self.tx() as conn:
            for _ in range(5):
                row = await (
                    await conn.execute(
                        "select * from sandbox_session where scope_key = %s and state = any(%s)",
                        (scope["key"], list(OPEN)),
                    )
                ).fetchone()
                if row:
                    return {**row, "opened": False}
                old = (
                    None
                    if kind == "sub"
                    else await (
                        await conn.execute(
                            """select * from sandbox b where root_task_id = %s and epoch = %s and space_id = %s and status = 'active'
                             and handle <> '{}' and not exists (select 1 from sandbox_session s where s.sandbox_id = b.sandbox_id)
                           for update skip locked""",
                            (scope["root_task_id"], scope["epoch"], scope["space_id"]),
                        )
                    ).fetchone()
                )
                row = await (
                    await conn.execute(
                        """insert into sandbox_session (session_id, scope_key, space_id, epoch, thread_root_id, root_task_id,
                             started_by, background, session_kind, owner_task_id, last_task_id, last_root_task_id, template, state,
                             sandbox_id, label_ids, reset_marker)
                           values (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                           on conflict (scope_key) where state not in ('closing', 'closed', 'failed') do nothing
                           returning *""",
                        (
                            new_id("ses"), scope["key"], scope["space_id"], scope["epoch"], scope["thread_root_id"],
                            scope["root_task_id"], scope["requested_by"], kind == "run", kind, owner, opener,
                            scope["root_task_id"], template,
                            "idle" if old else "waiting", old["sandbox_id"] if old else None,
                            old["label_ids"] if old else [], scope["reset_marker"],
                        ),
                    )
                ).fetchone()  # fmt: skip
                if row:
                    return {**row, "opened": True}
        raise RuntimeError("could not open a session")

    async def session(self, session_id: str) -> dict | None:
        return await self.one("select * from sandbox_session where session_id = %s", session_id)

    async def find(self, scope_key: str) -> dict | None:
        return await self.one(
            "select * from sandbox_session where scope_key = %s and state = any(%s)", scope_key, list(OPEN)
        )

    async def find_by_last_task(self, task_id: str) -> dict | None:
        """Best-effort hint lookup of an open session last used or owned by ``task_id``."""
        return await self.one(
            """select * from sandbox_session
               where state = any(%s) and (last_task_id = %s or owner_task_id = %s)
               order by last_used_at desc limit 1""",
            list(OPEN),
            task_id,
            task_id,
        )

    async def sandbox(self, sandbox_id: str | None) -> dict | None:
        return (
            await self.one("select * from sandbox where sandbox_id = %s", sandbox_id) if sandbox_id else None
        )

    async def mark_unreachable(self, sandbox_id: str, grace_seconds: float) -> bool:
        """Record the first moment a sandbox became unreachable; return True once it has stayed unknown past grace."""
        row = await self.one(
            """update sandbox
               set unreachable_since = coalesce(unreachable_since, now())
               where sandbox_id = %s
               returning (unreachable_since < now() - make_interval(secs => %s)) as gave_up""",
            sandbox_id,
            max(0.0, float(grace_seconds)),
        )
        return bool(row and row["gave_up"])

    async def clear_unreachable(self, sandbox_id: str) -> None:
        """Clear the unreachable timer once a sandbox answers a health check cleanly."""
        await self.one(
            "update sandbox set unreachable_since = null where sandbox_id = %s and unreachable_since is not null",
            sandbox_id,
        )
