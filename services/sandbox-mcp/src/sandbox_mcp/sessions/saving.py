from __future__ import annotations

import asyncio
import contextlib
import logging
from collections.abc import Awaitable, Callable

from sandbox_mcp.sessions.blob_uploads import BlobUploads
from sandbox_mcp.sessions.models import SaveReport, SessionLease
from sandbox_mcp.sessions.save_pass import SaveJob, SavePass
from sandbox_mcp.sessions.save_reports import SaveReports, _format_save_warning, error_text
from sandbox_mcp.snapshots.digests import digest
from sandbox_mcp.store.states import HOLDS_SANDBOX

log = logging.getLogger("conclave.sandbox.sessions")


_MAX_TRIES = 4
_MAX_FILES = 5000


class WorkspaceSaving(SaveReports, BlobUploads):
    async def save_workspace(
        self,
        held_or_sess: SessionLease | dict,
        *,
        handle: dict | None = None,
        interim: bool = False,
        own_paths: set[str] | None = None,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> SaveReport:
        """Save the changed files, and say what happened. A save that breaks never takes the step's own result with it.

        When ``interim=True`` (mid-step) or another tool/background job is active on the session, files open for
        writing or modified within ``save_settle_seconds`` (other than this call's ``own_paths``) are not saved as
        complete; their previous complete copy is preserved in the manifest.
        """
        if isinstance(held_or_sess, SessionLease):
            held: SessionLease | None = held_or_sess
            session_id, sandbox_id = held_or_sess.session_id, held_or_sess.sandbox_id
            handle = handle or held_or_sess.handle
        else:
            held = None
            session_id = held_or_sess["session_id"]
            sandbox_id = str(held_or_sess.get("sandbox_id") or "")
        job = SaveJob(session_id, sandbox_id, handle or {}, held, interim, own_paths, on_progress)
        try:
            return await self._save_workspace(job)
        except Exception as exc:
            log.exception("saving the files of session %s failed", session_id)
            error = error_text(exc)
            with contextlib.suppress(Exception):
                info = await self.store.save_info(session_id)
                await self.store.record_save_failure(
                    session_id, sandbox_id, error, info.unsaved_files if info else []
                )
            return SaveReport(state="failed", error=error, warning=_format_save_warning("failed", [], error))

    async def _save_workspace(self, job: SaveJob) -> SaveReport:
        """Incrementally save changed files in ``/work`` under the session's prefix and switch the manifest atomically."""
        if not job.sandbox_id or not job.handle:
            return job.report("none")
        for _ in range(_MAX_TRIES):
            info = await self.store.save_info(
                job.session_id, exclude_lease_id=job.lease_id, check_other_leases=not job.interim
            )
            if not info or info.state not in HOLDS_SANDBOX or info.sandbox_id != job.sandbox_id:
                return job.report(
                    "failed",
                    error="sandbox was lost or closed before files could be saved",
                    warning=(
                        "Warning: the sandbox was lost or closed before this step's changes could be saved; "
                        "previously saved files remain intact and will be restored on the next step."
                    ),
                    save_seq=info.save_seq if info else 0,
                )
            save = SavePass(job, info)
            report = (
                await self._find_changes(save)
                or await self._store_changes(save)
                or await self._switch_manifest(save)
            )
            if report:
                return report
        error = "concurrent save conflict"
        return job.report("failed", error=error, warning=_format_save_warning("failed", [], error))

    async def _find_changes(self, save: SavePass) -> SaveReport | None:
        """List the files in the sandbox. Returns a report if the save ends here."""
        job = save.job
        try:
            save.scan = await self._scan_work(
                save,
                interim=job.interim,
                settle_seconds=self.limits.save_settle_seconds,
                check_open_write=save.others_may_write,
                own_paths=job.own_paths,
            )
        except Exception as exc:
            return await self._report_failed_listing(save, exc)
        if save.scan.get("workspace_lost"):
            self._clear_healthy(job.sandbox_id)
            log.warning(
                "workspace marker missing or supervisor ended for session %s sandbox %s; preserving saved manifest",
                job.session_id,
                job.sandbox_id,
            )
            return await self._report_lost_workspace(save)
        self._note_healthy(job.sandbox_id)
        was_saved = save.info.save_state in ("saved", "none")
        if not save.has_changes and (job.interim or was_saved):
            return save.report_as_before(save.info.save_state, manifest_paths=tuple(sorted(save.known)))
        return None

    async def _scan_work(self, save: SavePass, **how) -> dict:
        return await self.backend.scan_work(
            save.job.handle,
            save.known,
            max_files=_MAX_FILES,
            max_file_bytes=self.limits.snapshot_max_file_bytes,
            expected_mark=save.info.workspace_mark,
            **how,
        )

    async def _store_changes(self, save: SavePass) -> SaveReport | None:
        """Put the content of the changed files into the storage. Returns a report if the save ends here."""
        job = save.job
        save.unstable = set(save.scan["unstable"])
        save.over_limit = dict(save.scan["over_limit"])
        changed = await self._hash_changed_files(save)
        if changed is None:
            return await self._report_lost_workspace(save)
        self._choose_files_to_save(save, changed)
        if job.interim and not save.to_store and not save.scan["deleted"] and not save.over_limit:
            return save.report_as_before(save.info.save_state)

        await self._upload_new_blobs(save)
        self._add_stored_files(save)
        is_as_before = save.files == save.known
        if save.storage_errors and is_as_before:
            unsaved = sorted({*save.storage_errors, *save.over_limit})
            return await self._report_not_saved(save, next(iter(save.storage_errors.values())), unsaved)
        others_are_active = job.interim or save.info.other_active_leases
        if others_are_active and is_as_before and not save.over_limit:
            return save.report_as_before(save.info.save_state)
        return None

    async def _hash_changed_files(self, save: SavePass) -> list[dict] | None:
        """The changed files with their digests, without those that keep changing. None if the workspace was lost."""
        hashed: list[dict] = []
        for entry in save.scan["changed"]:
            if entry.get("sha256"):
                hashed.append(entry)
                continue
            result = await self._hash_file(save, entry)
            if result is None and not save.others_may_write:
                await asyncio.sleep(0.05)
                rescan = await self._scan_work(
                    save, interim=False, settle_seconds=0.0, check_open_write=False
                )
                if rescan.get("workspace_lost"):
                    return None
                again = next((c for c in rescan["changed"] if c["path"] == entry["path"]), None)
                result = await self._hash_file(save, again) if again else None
            if result is None:
                save.unstable.add(entry["path"])
            else:
                hashed.append({"path": entry["path"], **result})
        return hashed

    async def _hash_file(self, save: SavePass, entry: dict) -> dict | None:
        return await self.backend.hash_work_file(
            save.job.handle,
            entry["path"],
            expected_size=int(entry["bytes"]),
            expected_mtime_ns=int(entry["mtime_ns"]),
            max_bytes=self.limits.snapshot_max_file_bytes,
        )

    async def _switch_manifest(self, save: SavePass) -> SaveReport | None:
        """Make the new list of files the current one. Returns None if another save was first, to try again."""
        job, info = save.job, save.info
        uri = self.snapshots.manifest_place(info.space_id, info.epoch, job.session_id, save.next_seq)
        manifest = save.manifest()
        reasons = save.reasons()
        unsaved = sorted(reasons)
        await self.store.register_manifest(job.session_id, uri, save.next_seq)
        try:
            await self._retry(lambda: self.snapshots.save(uri, info.space_id, manifest))
        except Exception as exc:
            all_unsaved = sorted({*save.to_store, *save.scan["deleted"], *unsaved})
            return await self._report_not_saved(save, error_text(exc), all_unsaved)
        if self._before_commit_hook is not None:
            await self._before_commit_hook(job.session_id, save.next_seq, uri)

        saved = {
            "save_state": "partial" if unsaved else "saved",
            "save_error": "; ".join(f"{path}: {reasons[path]}" for path in unsaved[:5]),
            "unsaved_files": unsaved,
        }
        manifest_sha = digest(manifest)
        total_bytes = sum(int(file["bytes"]) for file in save.files.values())
        status, saved_seq = await self.store.commit_save(
            job.session_id,
            job.sandbox_id,
            info.save_seq,
            manifest_uri=uri,
            manifest_sha=manifest_sha,
            manifest_files=save.files,
            total_bytes=total_bytes,
            referenced_uris=self._blob_uris(save),
            **saved,
        )
        if status == "conflict":
            return None
        if status != "ok":
            return save.report("failed", error="session closed or moved during save")
        if job.held is not None:
            job.held.session.update(
                saved,
                save_seq=saved_seq,
                snapshot_uri=uri,
                snapshot_sha=manifest_sha,
                snapshot_bytes=total_bytes,
                snapshot_files=len(save.files),
                snapshot_manifest=save.files,
            )
        return save.report(
            saved["save_state"],
            changed=True,
            uploaded_blobs=save.uploaded_blobs,
            saved_files=len(save.files),
            saved_bytes=total_bytes,
            unsaved=unsaved,
            error=saved["save_error"],
            warning=_format_save_warning(saved["save_state"], unsaved, saved["save_error"], reasons),
            save_seq=saved_seq,
            manifest_paths=tuple(sorted({*save.files, *unsaved})),
        )

    def _blob_uris(self, save: SavePass) -> list[str]:
        info = save.info
        return sorted(
            {
                self.snapshots.blob_place(
                    info.space_id,
                    info.epoch,
                    save.job.session_id,
                    str(file["sha256"]),
                    nonce=str(file.get("nonce") or "") or None,
                )
                for file in save.files.values()
                if file.get("sha256")
            }
        )
