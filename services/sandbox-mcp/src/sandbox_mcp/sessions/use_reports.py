from __future__ import annotations

import asyncio
import logging
import time

import httpx
from conclave_mcp_kit.guard import Call

from sandbox_mcp.sessions.errors import _refused_for_good
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.sessions.settings import AUDIT_ROUND_SECONDS, AUDIT_SECONDS

log = logging.getLogger("conclave.sandbox.sessions")


class UseReports:
    async def _note_use(self, call: Call, held: SessionLease) -> None:
        """Remember who works in the session now. A follow-up question's own record says so too, since it opened nothing."""
        sess, task_id, root_task_id = held.session, call.claims.task_id, call.claims.root_task
        if sess.get("last_task_id") == task_id:
            return
        try:
            used = await self.store.note_use(sess["session_id"], held.sandbox_id, task_id, root_task_id)
        except Exception as exc:
            log.error("the use of session %s was not logged: %s", sess["session_id"], exc)
            return
        sess.update(last_task_id=task_id, last_root_task_id=root_task_id)
        if used:
            await self._report_now(used, int(used.pop("event_id")))

    async def _report(self, record: dict, event_id: int | None) -> None:
        """Tell core about one event, and note that it needn't be told again. Raises if it has to be told later.

        Core keeps an event once however often it is sent, so sending one whose answer got lost does no harm."""
        refusal = None
        try:
            async with asyncio.timeout(AUDIT_SECONDS):
                await self.core.record_sandbox_audit(**record, source_event_id=event_id)
        except Exception as exc:
            if not _refused_for_good(exc):
                raise
            refusal = str(exc)[:500]
            log.error(
                "core will not take %s of session %s: %s", record["event_kind"], record["session_id"], exc
            )
        if event_id is not None:
            await self.store.reported(event_id, refusal)

    async def _report_now(self, record: dict, event_id: int | None) -> None:
        try:
            await self._report(record, event_id)
        except Exception as exc:
            what = (
                "will be sent to core again" if event_id is not None else "did not reach core's audit trail"
            )
            log.error("%s of session %s %s: %r", record["event_kind"], record["session_id"], what, exc)

    async def _report_waiting(self) -> int:
        """Tell core what it couldn't be told when it happened, in order. Returns how many events are settled.

        An event that core trips over is passed by until the next round, so that it never holds up the others. If core
        doesn't answer at all, a few tries are enough."""
        settled, silent, after, until = 0, 0, 0, time.monotonic() + AUDIT_ROUND_SECONDS
        while rows := await self.store.unreported(after):
            for row in rows:
                if time.monotonic() >= until:
                    return settled
                after = int(row.pop("event_id"))
                try:
                    await self._report(row, after)
                    settled, silent = settled + 1, 0
                except Exception as exc:
                    log.warning(
                        "%s of session %s will be sent again: %r", row["event_kind"], row["session_id"], exc
                    )
                    if not (isinstance(exc, httpx.HTTPStatusError) and exc.response.status_code == 500):
                        silent += 1
                    if silent >= 3:
                        raise
        return settled
