from __future__ import annotations

import asyncio
import contextlib
import json
import logging
import time
from collections.abc import Awaitable, Callable
from datetime import UTC, datetime

from sandbox_mcp.backends.base.limits import SMALL_FILE_BYTES
from sandbox_mcp.sessions.models import SaveReport, SessionLease
from sandbox_mcp.sessions.settings import _S3_CONCURRENCY, T
from sandbox_mcp.snapshots.digests import digest, new_blob_nonce
from sandbox_mcp.store.states import HOLDS_SANDBOX
from sandbox_mcp.worker import WorkerGone

log = logging.getLogger("conclave.sandbox.sessions")


def _update_held_lease(
    new_files: dict[str, dict],
    held_lease: SessionLease | None,
    unsaved_final,
    save_state,
    save_error,
    manifest_uri,
    manifest_sha,
    total_manifest_bytes,
    committed_seq,
) -> None:
    if held_lease is not None:
        held_lease.session.update(
            {
                "save_seq": committed_seq,
                "save_state": save_state,
                "save_error": save_error,
                "unsaved_files": unsaved_final,
                "snapshot_uri": manifest_uri,
                "snapshot_sha": manifest_sha,
                "snapshot_bytes": total_manifest_bytes,
                "snapshot_files": len(new_files),
                "snapshot_manifest": new_files,
            }
        )


class WorkspaceSaving:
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

    async def save_workspace(
        self,
        held_or_sess: SessionLease | dict,
        *,
        handle: dict | None = None,
        interim: bool = False,
        own_paths: set[str] | None = None,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> SaveReport:
        """Save the changed files, and say what happened. A save that breaks never takes the step's own result with it."""
        try:
            return await self._save_workspace(
                held_or_sess, handle=handle, interim=interim, own_paths=own_paths, on_progress=on_progress
            )
        except Exception as exc:
            in_use = isinstance(held_or_sess, SessionLease)
            session_id = held_or_sess.session_id if in_use else held_or_sess["session_id"]
            sandbox_id = held_or_sess.sandbox_id if in_use else str(held_or_sess.get("sandbox_id") or "")
            log.exception("saving the files of session %s failed", session_id)
            err = str(exc)[:200] or type(exc).__name__
            with contextlib.suppress(Exception):
                info = await self.store.save_info(session_id)
                await self.store.record_save_failure(
                    session_id, sandbox_id, err, info.unsaved_files if info else []
                )
            return SaveReport(state="failed", error=err, warning=self._format_save_warning("failed", [], err))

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

    async def _upload_new_blobs(
        self,
        on_progress: Callable[[], Awaitable[None]] | None,
        session_id,
        box_handle,
        space_id,
        epoch,
        known: dict[str, dict],
        unstable_set: set[str],
        new_files: dict[str, dict],
        to_include: dict[str, dict],
    ):
        shas_needed = sorted({e["sha256"] for e in to_include.values()})
        already = await self.store.existing_blobs(session_id, shas_needed)
        if already:
            head_sem = asyncio.Semaphore(_S3_CONCURRENCY)

            async def _check_exists(
                sha_k: str, uri_k: str, sem: asyncio.Semaphore = head_sem
            ) -> tuple[str, str, bool]:
                async with sem:
                    try:
                        return sha_k, uri_k, bool(await self.snapshots.exists(uri_k))
                    except Exception:
                        return sha_k, uri_k, False

            vanished_uris: list[str] = []
            for sha_k, uri_k, present in await asyncio.gather(
                *(_check_exists(sha, existing_uri) for sha, existing_uri in list(already.items()))
            ):
                if not present:
                    vanished_uris.append(uri_k)
                    already.pop(sha_k, None)
            if vanished_uris:
                await self.store.invalidate_blobs(session_id, vanished_uris)

        by_sha: dict[str, list[dict]] = {}
        for entry in to_include.values():
            if entry["sha256"] not in already:
                by_sha.setdefault(entry["sha256"], []).append(entry)

        uploaded_blobs = 0
        storage_errors: dict[str, str] = {}
        small_specs: list[dict] = []
        large_specs: list[tuple[str, list[dict], dict, str]] = []
        sha_uris: dict[str, str] = {}
        blobs_to_register: list[tuple[str, str, int]] = []
        for sha, entries in by_sha.items():
            rep = entries[0]
            nonce = new_blob_nonce()
            blob_uri = self.snapshots.blob_place(space_id, epoch, session_id, sha, nonce=nonce)
            blobs_to_register.append((sha, blob_uri, int(rep["bytes"])))
            sha_uris[sha] = blob_uri
            if int(rep["bytes"]) <= SMALL_FILE_BYTES:
                small_specs.append({**rep, "sha256": sha, "uri": blob_uri})
            else:
                large_specs.append((sha, entries, rep, blob_uri))
        if blobs_to_register:
            await self.store.register_blobs(session_id, blobs_to_register)

        if small_specs:
            batch_outcomes = await self.backend.upload_work_files_batch(
                box_handle,
                small_specs,
                max_bytes=self.limits.snapshot_max_file_bytes,
                snapshots=self.snapshots,
                space=space_id,
                on_progress=on_progress,
                retry=self._retry,
            )
            uploaded_small_uris: list[str] = []
            for spec in small_specs:
                sha = spec["sha256"]
                entries = by_sha[sha]
                blob_uri = sha_uris[sha]
                outcome, detail = batch_outcomes.get(sha, ("unstable", "missing from batch"))
                if outcome == "ok":
                    uploaded_small_uris.append(blob_uri)
                    already[sha] = blob_uri
                    uploaded_blobs += 1
                elif outcome == "unstable":
                    for e in entries:
                        unstable_set.add(e["path"])
                        if e["path"] in known:
                            new_files[e["path"]] = known[e["path"]]
                else:
                    err_s = detail or "storage error"
                    for e in entries:
                        storage_errors[e["path"]] = err_s
            if uploaded_small_uris:
                await self.store.mark_blobs_uploaded(session_id, uploaded_small_uris)

        for sha, entries, rep, blob_uri in large_specs:
            try:
                ok = await self._retry(
                    lambda r=rep, u=blob_uri, s=sha, sp=space_id: self.backend.upload_work_file(
                        box_handle,
                        r["path"],
                        expected_sha=s,
                        expected_size=int(r["bytes"]),
                        expected_mtime_ns=int(r["mtime_ns"]),
                        max_bytes=self.limits.snapshot_max_file_bytes,
                        snapshots=self.snapshots,
                        uri=u,
                        space=sp,
                        on_progress=on_progress,
                    )
                )
            except Exception as exc:
                err_s = str(exc)[:200] or type(exc).__name__
                for e in entries:
                    storage_errors[e["path"]] = err_s
                continue
            if not ok:
                for e in entries:
                    unstable_set.add(e["path"])
                    if e["path"] in known:
                        new_files[e["path"]] = known[e["path"]]
                continue
            await self.store.mark_blob_uploaded(session_id, blob_uri)
            already[sha] = blob_uri
            uploaded_blobs += 1
        return already, uploaded_blobs, storage_errors

    def _choose_files_to_save(
        self,
        known: dict[str, dict],
        unstable_set: set[str],
        scan,
        over_limit_reasons: dict[str, str],
        hashed_changed: list[dict],
    ):
        new_files: dict[str, dict] = dict(scan["unchanged"])
        for p in unstable_set:
            if p in known:
                new_files[p] = known[p]

        total_bytes = sum(int(m["bytes"]) for m in new_files.values())
        to_include: dict[str, dict] = {}
        for entry in sorted(hashed_changed, key=lambda e: (int(e["bytes"]), str(e["path"]))):
            p = entry["path"]
            sz = int(entry["bytes"])
            if total_bytes + sz > self.limits.snapshot_max_bytes:
                over_limit_reasons[p] = (
                    f"exceeds {self.limits.snapshot_max_bytes // 1_000_000} MB workspace save limit"
                )
                continue
            to_include[p] = entry
            total_bytes += sz
        return new_files, to_include

    def _drop_unstored_files(
        self,
        unstable_set: set[str],
        new_files: dict[str, dict],
        to_include: dict[str, dict],
        already,
        storage_errors,
    ) -> None:
        for p, entry in to_include.items():
            if p in storage_errors or p in unstable_set:
                continue
            if entry["sha256"] in already:
                item_meta: dict = {
                    "sha256": entry["sha256"],
                    "bytes": int(entry["bytes"]),
                    "mtime_ns": int(entry["mtime_ns"]),
                    "mode": int(entry["mode"]),
                }
                b_nonce = self.snapshots.blob_nonce_from_uri(already[entry["sha256"]])
                if b_nonce:
                    item_meta["nonce"] = b_nonce
                new_files[p] = item_meta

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

    async def _save_workspace(
        self,
        held_or_sess: SessionLease | dict,
        *,
        handle: dict | None = None,
        interim: bool = False,
        own_paths: set[str] | None = None,
        on_progress: Callable[[], Awaitable[None]] | None = None,
    ) -> SaveReport:
        """Incrementally save changed files in ``/work`` under the session's prefix and switch the manifest atomically.

        When ``interim=True`` (mid-step) or another tool/background job is active on the session, files open for
        writing or modified within ``save_settle_seconds`` (other than this call's ``own_paths``) are not saved as
        complete; their previous complete copy is preserved in the manifest.
        """
        t0 = time.perf_counter()
        if isinstance(held_or_sess, SessionLease):
            session_id = held_or_sess.session_id
            sandbox_id = held_or_sess.sandbox_id
            box_handle = handle or held_or_sess.handle
            held_lease: SessionLease | None = held_or_sess
            lease_id: str | None = held_or_sess.lease.get("lease_id")
        else:
            session_id = held_or_sess["session_id"]
            sandbox_id = str(held_or_sess.get("sandbox_id") or "")
            box_handle = handle or {}
            held_lease = None
            lease_id = None

        if not sandbox_id or not box_handle:
            return SaveReport(state="none", elapsed_ms=round((time.perf_counter() - t0) * 1000, 2))

        for _ in range(4):
            info = await self.store.save_info(
                session_id, exclude_lease_id=lease_id, check_other_leases=not interim
            )
            if not info or info.state not in HOLDS_SANDBOX or info.sandbox_id != sandbox_id:
                return SaveReport(
                    state="failed",
                    error="sandbox was lost or closed before files could be saved",
                    warning=(
                        "Warning: the sandbox was lost or closed before this step's changes could be saved; "
                        "previously saved files remain intact and will be restored on the next step."
                    ),
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=info.save_seq if info else 0,
                )
            space_id = info.space_id
            epoch = info.epoch
            expected_seq = info.save_seq
            prev_state = info.save_state
            known: dict[str, dict] = dict(info.snapshot_manifest)
            other_active = (not interim) and info.other_active_leases
            concurrent_writer = interim or other_active or info.has_jobs

            try:
                scan = await self.backend.scan_work(
                    box_handle,
                    known,
                    max_files=5000,
                    max_file_bytes=self.limits.snapshot_max_file_bytes,
                    interim=interim,
                    settle_seconds=self.limits.save_settle_seconds,
                    check_open_write=concurrent_writer,
                    own_paths=own_paths,
                    expected_mark=info.workspace_mark,
                )
            except Exception as exc:
                return await self._report_failed_listing(
                    session_id, sandbox_id, exc, info, t0, box_handle, expected_seq
                )

            if scan.get("workspace_lost"):
                return await self._report_lost_workspace(
                    session_id, sandbox_id, info, t0, box_handle, expected_seq
                )

            self._note_healthy(sandbox_id)
            no_changes = not scan["changed"] and not scan["deleted"] and not scan["over_limit"]
            if no_changes and (interim or prev_state in ("saved", "none")):
                return SaveReport(
                    state=prev_state,
                    changed=False,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                    manifest_paths=tuple(sorted(known.keys())),
                )

            unstable_set: set[str] = set(scan["unstable"])
            over_limit_reasons: dict[str, str] = {p: r for p, r in scan["over_limit"]}
            hashed_changed: list[dict] = []

            for entry in scan["changed"]:
                if entry.get("sha256"):
                    hashed_changed.append(entry)
                    continue
                hashed = await self.backend.hash_work_file(
                    box_handle,
                    entry["path"],
                    expected_size=int(entry["bytes"]),
                    expected_mtime_ns=int(entry["mtime_ns"]),
                    max_bytes=self.limits.snapshot_max_file_bytes,
                )
                if hashed is None and not concurrent_writer:
                    await asyncio.sleep(0.05)
                    rescan = await self.backend.scan_work(
                        box_handle,
                        known,
                        max_files=5000,
                        max_file_bytes=self.limits.snapshot_max_file_bytes,
                        interim=False,
                        settle_seconds=0.0,
                        check_open_write=False,
                        expected_mark=info.workspace_mark,
                    )
                    if rescan.get("workspace_lost"):
                        return await self._report_missing_sandbox(
                            session_id, sandbox_id, info, t0, box_handle, expected_seq
                        )
                    match = next((c for c in rescan["changed"] if c["path"] == entry["path"]), None)
                    if match:
                        hashed = await self.backend.hash_work_file(
                            box_handle,
                            match["path"],
                            expected_size=int(match["bytes"]),
                            expected_mtime_ns=int(match["mtime_ns"]),
                            max_bytes=self.limits.snapshot_max_file_bytes,
                        )
                if hashed is None:
                    unstable_set.add(entry["path"])
                else:
                    hashed_changed.append({"path": entry["path"], **hashed})

            new_files, to_include = self._choose_files_to_save(
                known, unstable_set, scan, over_limit_reasons, hashed_changed
            )

            if interim and not to_include and not scan["deleted"] and not over_limit_reasons:
                return SaveReport(
                    state=prev_state,
                    changed=False,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            already, uploaded_blobs, storage_errors = await self._upload_new_blobs(
                on_progress,
                session_id,
                box_handle,
                space_id,
                epoch,
                known,
                unstable_set,
                new_files,
                to_include,
            )

            self._drop_unstored_files(unstable_set, new_files, to_include, already, storage_errors)

            for p in storage_errors:
                if p in known:
                    new_files[p] = known[p]
            if storage_errors and new_files == known:
                return await self._report_storage_failure(
                    session_id,
                    sandbox_id,
                    info,
                    t0,
                    expected_seq,
                    known,
                    uploaded_blobs,
                    storage_errors,
                    over_limit_reasons,
                )

            if (interim or other_active) and new_files == known and not over_limit_reasons:
                return SaveReport(
                    state=prev_state,
                    changed=False,
                    uploaded_blobs=uploaded_blobs,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            next_seq = expected_seq + 1
            report_unstable = set() if concurrent_writer else set(unstable_set)
            unsaved_final = sorted(set(over_limit_reasons.keys()) | report_unstable | set(storage_errors))
            reasons = {**over_limit_reasons, **storage_errors}
            for p in report_unstable:
                reasons.setdefault(p, "file kept changing while saving")
            save_state = "partial" if unsaved_final else "saved"
            save_error = "; ".join(f"{p}: {reasons.get(p, 'not saved')}" for p in unsaved_final[:5])

            manifest_uri = self.snapshots.manifest_place(space_id, epoch, session_id, next_seq)
            manifest_doc = {
                "version": 1,
                "session_id": session_id,
                "space_id": space_id,
                "epoch": epoch,
                "seq": next_seq,
                "saved_at": datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ"),
                "files": new_files,
                "unsaved": unsaved_final,
            }
            manifest_bytes = json.dumps(manifest_doc, sort_keys=True, separators=(",", ":")).encode("utf-8")
            manifest_sha = digest(manifest_bytes)
            await self.store.register_manifest(session_id, manifest_uri, next_seq)

            try:
                await self._retry(
                    lambda u=manifest_uri, b=manifest_bytes, sp=space_id: self.snapshots.save(u, sp, b)
                )
            except Exception as exc:
                err_msg = str(exc)[:200] or type(exc).__name__
                unsaved = sorted(set(to_include.keys()) | set(scan["deleted"]) | set(unsaved_final))
                await self.store.record_save_failure(session_id, sandbox_id, err_msg, unsaved)
                return SaveReport(
                    state="failed",
                    changed=True,
                    uploaded_blobs=uploaded_blobs,
                    saved_files=len(known),
                    saved_bytes=info.snapshot_bytes,
                    unsaved=unsaved,
                    error=err_msg,
                    warning=self._format_save_warning("failed", unsaved, err_msg),
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            if self._before_commit_hook is not None:
                await self._before_commit_hook(session_id, next_seq, manifest_uri)

            referenced_uris = sorted(
                {
                    self.snapshots.blob_place(
                        space_id, epoch, session_id, str(m["sha256"]), nonce=str(m.get("nonce") or "") or None
                    )
                    for m in new_files.values()
                    if m.get("sha256")
                }
            )
            total_manifest_bytes = sum(int(m["bytes"]) for m in new_files.values())
            commit_status, committed_seq = await self.store.commit_save(
                session_id,
                sandbox_id,
                expected_seq,
                manifest_uri=manifest_uri,
                manifest_sha=manifest_sha,
                manifest_files=new_files,
                total_bytes=total_manifest_bytes,
                unsaved_files=unsaved_final,
                save_state=save_state,
                save_error=save_error,
                referenced_uris=referenced_uris,
            )
            if commit_status == "conflict":
                continue
            if commit_status != "ok":
                return SaveReport(
                    state="failed",
                    error="session closed or moved during save",
                    elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                    save_seq=expected_seq,
                )

            _update_held_lease(
                new_files,
                held_lease,
                unsaved_final,
                save_state,
                save_error,
                manifest_uri,
                manifest_sha,
                total_manifest_bytes,
                committed_seq,
            )
            warning = self._format_save_warning(save_state, unsaved_final, save_error, reasons)
            return SaveReport(
                state=save_state,
                changed=True,
                uploaded_blobs=uploaded_blobs,
                saved_files=len(new_files),
                saved_bytes=total_manifest_bytes,
                unsaved=unsaved_final,
                error=save_error,
                warning=warning,
                elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
                save_seq=committed_seq,
                manifest_paths=tuple(sorted(set(new_files.keys()) | set(unsaved_final))),
            )

        return SaveReport(
            state="failed",
            error="concurrent save conflict",
            warning=self._format_save_warning("failed", [], "concurrent save conflict"),
            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
        )

    async def run_with_periodic_save(
        self,
        held: SessionLease,
        coro: Awaitable[T],
        *,
        on_cancel: Callable[[], Awaitable[object]] | None = None,
    ) -> tuple[T, SaveReport]:
        """Run ``coro`` while periodically saving completed files, then ALWAYS run a final save pass before returning."""
        stop_periodic = asyncio.Event()

        async def _periodic() -> None:
            interval = max(0.1, float(self.limits.save_interval_seconds))
            while not stop_periodic.is_set():
                try:
                    await asyncio.wait_for(stop_periodic.wait(), timeout=interval)
                    return
                except TimeoutError:
                    pass
                if stop_periodic.is_set():
                    return
                try:
                    await self.save_workspace(held, interim=True)
                except asyncio.CancelledError:
                    raise
                except Exception as exc:
                    log.warning("periodic save for %s failed: %s", held.session_id, exc)

        periodic_task = asyncio.create_task(_periodic())
        cancelled = False
        try:
            result = await coro
        except asyncio.CancelledError:
            cancelled = True
            stop_periodic.set()
            periodic_task.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await periodic_task
            if on_cancel is not None:
                with contextlib.suppress(Exception):
                    await asyncio.shield(asyncio.wait_for(on_cancel(), timeout=5.0))
                await asyncio.sleep(0.1)
            with contextlib.suppress(Exception):
                if await self.backend.alive(held.handle):
                    await asyncio.shield(
                        asyncio.wait_for(self.save_workspace(held, interim=False), timeout=15.0)
                    )
            raise
        except WorkerGone:
            stop_periodic.set()
            periodic_task.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await periodic_task
            raise
        except Exception:
            stop_periodic.set()
            periodic_task.cancel()
            with contextlib.suppress(asyncio.CancelledError, Exception):
                await periodic_task
            with contextlib.suppress(Exception):
                if await self.backend.alive(held.handle):
                    await self.save_workspace(held, interim=False)
            raise
        finally:
            if not cancelled and not periodic_task.done():
                stop_periodic.set()
                try:
                    await asyncio.wait_for(periodic_task, timeout=15.0)
                except (TimeoutError, asyncio.CancelledError, Exception):
                    periodic_task.cancel()
                    with contextlib.suppress(asyncio.CancelledError, Exception):
                        await periodic_task

        report = await self.save_workspace(held, interim=False)
        return result, report
