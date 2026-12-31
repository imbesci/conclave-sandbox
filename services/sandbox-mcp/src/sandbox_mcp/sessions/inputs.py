from __future__ import annotations

import asyncio
import contextlib
import logging
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager

from conclave_mcp_kit.guard import Call

from sandbox_mcp.sessions.models import SavedHold, SessionLease
from sandbox_mcp.sessions.settings import SERVER

log = logging.getLogger("conclave.sandbox.sessions")


class SessionInputs:
    async def taint(self, call: Call, held: SessionLease, extra: list[int] | None = None) -> list[int]:
        """Record the task tree's context labels plus ``extra`` onto the session BEFORE data enters it."""
        context = await self.core.label_set(call.claims.task_id)
        combined = sorted(set(context) | set(extra or []))
        try:
            labels = await self.store.add_labels(held.session_id, combined)
        except LookupError as exc:
            raise PermissionError("this session was closed") from exc
        held.session["label_ids"] = labels
        held.sandbox["label_ids"] = labels
        held.synced_labels = None
        return labels

    async def record_input(
        self, held: SessionLease, artifact_id: str, name: str, path: str, label_ids: list[int]
    ) -> None:
        held.synced_labels = None
        await self.store.add_input(held.session_id, artifact_id, name, path, label_ids)

    async def sync_reads(self, call: Call, held: SessionLease) -> list[int]:
        """Ensure core's read_log for this task tree contains EVERY label and input that ever entered the session."""
        try:
            missing_labels, missing_inputs, _, state, all_labels = await self.store.unrecorded_with_state(
                held.session_id, call.claims.root_task
            )
        except LookupError as exc:
            raise PermissionError("this session was closed") from exc
        reads: list[dict] = []
        covered: set[int] = set()
        for inp in missing_inputs:
            inp_labels = sorted(set(inp.get("label_ids") or []))
            for idx, lid in enumerate(inp_labels):
                covered.add(lid)
                entry: dict = {"label_id": lid, "object_ref": f"input:{inp['artifact_id']}"}
                if idx == 0:
                    entry["evidence"] = {
                        "kind": "sandbox_cell",
                        "title": f"Session input: {inp['name']}",
                        "artifact_id": inp["artifact_id"],
                        "inputs": [inp.get("path") or inp["name"]],
                        "code": f"# Loaded in this session from {inp['artifact_id']} -> {inp.get('path') or inp['name']}",
                    }
                reads.append(entry)
        for lid in missing_labels:
            if lid not in covered:
                reads.append({"label_id": lid, "object_ref": "derived"})
        if reads:
            await self.core.record_reads(call.claims.task_id, SERVER, reads)
        if missing_labels or missing_inputs:
            await self.store.recorded(
                held.session_id,
                call.claims.root_task,
                missing_labels,
                [i["artifact_id"] for i in missing_inputs],
            )
            fresh = await self.store.session(held.session_id)
            if not fresh or fresh["state"] in ("closing", "closed", "failed"):
                raise PermissionError("this session was closed")
            all_labels = list(fresh["label_ids"])
        elif state in ("closing", "closed", "failed"):
            raise PermissionError("this session was closed")
        held.session["label_ids"] = all_labels
        held.synced_labels = frozenset(all_labels)
        return list(all_labels)

    @asynccontextmanager
    async def _hold_saved(
        self, session_id: str, task_id: str, tool: str, whose: str
    ) -> AsyncIterator[SavedHold | None]:
        """Keep another session's saved files from being cleaned up meanwhile. None if that session is gone.

        Raises at the end if they weren't kept the whole time, so nothing after the block works with files that may be
        gone."""
        lease = await self.store.hold_saved(session_id, task_id, f"{tool}:source", self.limits.lease_seconds)
        if not lease:
            yield None
            return
        hold = SavedHold()

        async def renew() -> None:
            while not hold.lost:
                await asyncio.sleep(max(1.0, self.limits.lease_seconds / 3.0))
                try:
                    hold.lost = not await self.store.renew(lease["lease_id"], self.limits.lease_seconds)
                except Exception as exc:
                    log.warning("lease %s was not renewed, trying again: %s", lease["lease_id"], exc)

        renewer = asyncio.create_task(renew())
        try:
            yield hold
            if hold.lost or not await self.store.renew(lease["lease_id"], self.limits.lease_seconds):
                raise RuntimeError(f"{whose}'s files were let go before they were all copied; try again")
        finally:
            renewer.cancel()
            with contextlib.suppress(asyncio.CancelledError):
                await renewer
            try:
                await self.store.drop_lease(lease["lease_id"])
            except Exception as exc:
                log.warning("lease %s was not given back and runs out by itself: %s", lease["lease_id"], exc)
