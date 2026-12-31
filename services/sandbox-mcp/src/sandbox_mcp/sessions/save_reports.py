from __future__ import annotations

import contextlib
import logging

from sandbox_mcp.sessions.models import SaveReport
from sandbox_mcp.sessions.save_pass import SavePass

log = logging.getLogger("conclave.sandbox.sessions")


def _first_names(names: list[str]) -> str:
    more = f" (+{len(names) - 8} more)" if len(names) > 8 else ""
    return ", ".join(names[:8]) + more


def error_text(exc: Exception) -> str:
    return str(exc)[:200] or type(exc).__name__


def _format_save_warning(
    state: str, unsaved: list[str], error: str, reasons: dict[str, str] | None = None
) -> str:
    if state == "partial":
        shown = _first_names([f"{p} ({reasons[p]})" if reasons and p in reasons else p for p in unsaved])
        return (
            f"Warning: {len(unsaved)} file(s) could not be saved to durable storage: {shown}. "
            "They remain in the live sandbox while limits allow, but will be lost if the sandbox stops or is evicted."
        )
    if state == "failed":
        which = f" Unsaved files: {_first_names(unsaved)}." if unsaved else ""
        return (
            f"Warning: failed to save workspace files to durable storage ({error or 'storage error'}).{which} "
            "The sandbox will stay alive as long as limits allow."
        )
    return ""


class SaveReports:
    async def _report_failed_listing(self, save: SavePass, exc: Exception) -> SaveReport:
        """The files in the sandbox could not be listed: the sandbox is gone, or something is wrong with it."""
        job = save.job
        error = str(exc)[:300]
        health, _ = await self._probe_alive_and_mark(job.handle, save.info.workspace_mark)
        if health == "dead":
            await self._give_up_sandbox(save)
        else:
            if health == "unknown":
                await self._handle_unknown_health(job.sandbox_id)
            await self.store.record_save_failure(
                job.session_id, job.sandbox_id, error, list(save.info.unsaved_files)
            )
        return save.report("failed", error=error, warning=_format_save_warning("failed", [], error))

    async def _give_up_sandbox(self, save: SavePass) -> None:
        job, info = save.job, save.info
        notice = self._lost_sandbox_notice(
            {
                "snapshot_uri": info.snapshot_uri,
                "snapshot_sha": info.snapshot_sha,
                "snapshot_files": info.snapshot_files,
            }
        )
        await self.store.lose_sandbox(job.session_id, notice, sandbox_id=job.sandbox_id)
        with contextlib.suppress(Exception):
            await self._destroy_box(job.sandbox_id, job.handle)

    async def _report_lost_workspace(self, save: SavePass) -> SaveReport:
        await self._give_up_sandbox(save)
        return save.report(
            "failed",
            error="workspace was lost; saved files preserved for restore",
            warning=(
                "Warning: the sandbox workspace was lost; previously saved files were preserved "
                "and will be restored on the next step."
            ),
        )

    async def _report_not_saved(self, save: SavePass, error: str, unsaved: list[str]) -> SaveReport:
        """The storage did not take the files, so the save of before stays the current one."""
        await self.store.record_save_failure(save.job.session_id, save.job.sandbox_id, error, unsaved)
        return save.report_as_before(
            "failed",
            changed=True,
            unsaved=unsaved,
            error=error,
            warning=_format_save_warning("failed", unsaved, error),
        )
