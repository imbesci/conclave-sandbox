from __future__ import annotations

import contextlib
import logging
import time

from sandbox_mcp.sessions.models import SaveReport

log = logging.getLogger("conclave.sandbox.sessions")


class SaveReports:
    @staticmethod
    def _format_save_warning(
        state: str, unsaved: list[str], error: str, reasons: dict[str, str] | None = None
    ) -> str:
        if state == "partial":
            shown = ", ".join(f"{p} ({reasons[p]})" if reasons and p in reasons else p for p in unsaved[:8])
            extra = f" (+{len(unsaved) - 8} more)" if len(unsaved) > 8 else ""
            return (
                f"Warning: {len(unsaved)} file(s) could not be saved to durable storage: {shown}{extra}. "
                "They remain in the live sandbox while limits allow, but will be lost if the sandbox stops or is evicted."
            )
        if state == "failed":
            names = ", ".join(unsaved[:8]) + (f" (+{len(unsaved) - 8} more)" if len(unsaved) > 8 else "")
            which = f" Unsaved files: {names}." if names else ""
            return (
                f"Warning: failed to save workspace files to durable storage ({error or 'storage error'}).{which} "
                "The sandbox will stay alive as long as limits allow."
            )
        return ""

    async def _report_failed_listing(
        self, session_id, sandbox_id, exc, info, t0, box_handle, expected_seq
    ) -> SaveReport:
        err = str(exc)[:300]
        probe_state, _ = await self._probe_alive_and_mark(box_handle, info.workspace_mark)
        if probe_state == "dead":
            notice = self._lost_sandbox_notice(
                {
                    "snapshot_uri": info.snapshot_uri,
                    "snapshot_sha": info.snapshot_sha,
                    "snapshot_files": info.snapshot_files,
                }
            )
            await self.store.lose_sandbox(session_id, notice, sandbox_id=sandbox_id)
            with contextlib.suppress(Exception):
                await self._destroy_box(sandbox_id, box_handle)
        else:
            if probe_state == "unknown":
                await self._handle_unknown_health(sandbox_id)
            await self.store.record_save_failure(session_id, sandbox_id, err, list(info.unsaved_files))
        return SaveReport(
            state="failed",
            error=err,
            warning=self._format_save_warning("failed", [], err),
            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
            save_seq=expected_seq,
        )

    async def _report_lost_workspace(
        self, session_id, sandbox_id, info, t0, box_handle, expected_seq
    ) -> SaveReport:
        self._clear_healthy(sandbox_id)
        log.warning(
            "workspace marker missing or supervisor ended for session %s sandbox %s; preserving saved manifest",
            session_id,
            sandbox_id,
        )
        notice = self._lost_sandbox_notice(
            {
                "snapshot_uri": info.snapshot_uri,
                "snapshot_sha": info.snapshot_sha,
                "snapshot_files": info.snapshot_files,
            }
        )
        await self.store.lose_sandbox(session_id, notice, sandbox_id=sandbox_id)
        with contextlib.suppress(Exception):
            await self._destroy_box(sandbox_id, box_handle)
        return SaveReport(
            state="failed",
            error="workspace was lost; saved files preserved for restore",
            warning=(
                "Warning: the sandbox workspace was lost; previously saved files were preserved "
                "and will be restored on the next step."
            ),
            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
            save_seq=expected_seq,
        )

    async def _report_missing_sandbox(
        self, session_id, sandbox_id, info, t0, box_handle, expected_seq
    ) -> SaveReport:
        notice = self._lost_sandbox_notice(
            {
                "snapshot_uri": info.snapshot_uri,
                "snapshot_sha": info.snapshot_sha,
                "snapshot_files": info.snapshot_files,
            }
        )
        await self.store.lose_sandbox(session_id, notice, sandbox_id=sandbox_id)
        with contextlib.suppress(Exception):
            await self._destroy_box(sandbox_id, box_handle)
        return SaveReport(
            state="failed",
            error="workspace was lost; saved files preserved for restore",
            warning=(
                "Warning: the sandbox workspace was lost; previously saved files were preserved "
                "and will be restored on the next step."
            ),
            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
            save_seq=expected_seq,
        )

    async def _report_storage_failure(
        self,
        session_id,
        sandbox_id,
        info,
        t0,
        expected_seq,
        known: dict[str, dict],
        uploaded_blobs,
        storage_errors,
        over_limit_reasons: dict[str, str],
    ) -> SaveReport:
        unsaved = sorted(set(storage_errors.keys()) | set(over_limit_reasons.keys()))
        err_msg = next(iter(storage_errors.values()))
        await self.store.record_save_failure(session_id, sandbox_id, err_msg, unsaved)
        warning = self._format_save_warning("failed", unsaved, err_msg)
        return SaveReport(
            state="failed",
            changed=True,
            uploaded_blobs=uploaded_blobs,
            saved_files=len(known),
            saved_bytes=info.snapshot_bytes,
            unsaved=unsaved,
            error=err_msg,
            warning=warning,
            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
            save_seq=expected_seq,
        )
