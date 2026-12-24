"""One session per conversation, apart from the sandbox it happens to be running in.

A session outlives questions and outlives sandboxes: while idle its files are packed into the snapshot store and its
sandbox is destroyed; when the conversation returns it gets a clean sandbox (preferring the warm pool), restores its
files, and tells the agent that Python restarted.

Every label and loaded input that ever enters a session accumulates on the session record and is synced to core's
``read_log`` for every later task tree that touches the session BEFORE any output or artifact is returned.
"""

from __future__ import annotations

import asyncio
import contextlib
import logging
import os
import secrets
import socket
import time
import uuid
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from dataclasses import dataclass

from conclave_mcp_kit import CoreClient
from conclave_mcp_kit.guard import Call

from .backends import Backend
from .config import Limits
from .snapshots import SnapshotMissing, SnapshotStore, digest
from .store import SandboxStore
from .worker import Worker, WorkerBusy, WorkerGone

log = logging.getLogger("conclave.sandbox.sessions")
SERVER = "sandbox"


class SessionBusy(Exception):
    """The session is busy or sandbox capacity is full; caller should show this plain message."""


@dataclass
class SessionLease:
    """An active, lease-protected hold on a running session and its sandbox."""

    session: dict
    sandbox: dict
    scope: dict
    lease: dict
    notice: str = ""

    @property
    def session_id(self) -> str:
        return self.session["session_id"]

    @property
    def sandbox_id(self) -> str:
        return self.sandbox["sandbox_id"]

    @property
    def handle(self) -> dict:
        return self.sandbox["handle"]


class SessionManager:
    def __init__(
        self,
        core: CoreClient,
        backend: Backend,
        store: SandboxStore,
        snapshots: SnapshotStore,
        limits: Limits | None = None,
    ) -> None:
        self.core = core
        self.backend = backend
        self.store = store
        self.snapshots = snapshots
        self.limits = limits or Limits()
        self.worker = Worker(backend)
        self.holder = f"{socket.gethostname()}:{os.getpid()}:{uuid.uuid4().hex[:8]}"

    # Scope & session resolution

    async def _resolve_scope(self, call: Call, template: str = "python") -> tuple[dict, dict]:
        """Ask core which session this task belongs to, enforce reset markers and live label entitlements.

        Fails closed: if the requester lost access to any label in the session or the epoch was revoked, the session
        is closed permanently before refusing.
        """
        scope = await self.core.sandbox_scope(call.claims.task_id, [])
        existing = await self.store.find(scope["key"])
        if scope.get("revoked"):
            if existing:
                await self.close_session(existing["session_id"], "revoked")
            raise PermissionError("access changed; this session is closed")
        if not scope.get("running"):
            if existing and scope.get("background"):
                await self.close_session(existing["session_id"], "ended")
            raise PermissionError("task is no longer running")
        if not scope.get("allowed"):
            if existing:
                await self.close_session(existing["session_id"], "access_changed")
            raise PermissionError("access changed; this session is closed")

        if existing and int(scope.get("reset_marker") or 0) > int(existing.get("reset_marker") or 0):
            await self.close_session(existing["session_id"], "reset")
            existing = None

        if existing and existing.get("label_ids"):
            recheck = await self.core.sandbox_scope(call.claims.task_id, list(existing["label_ids"]))
            if not recheck.get("allowed"):
                await self.close_session(existing["session_id"], "revoked" if recheck.get("revoked") else "access_changed")
                raise PermissionError("access changed; this session is closed")
            if int(recheck.get("reset_marker") or 0) > int(existing.get("reset_marker") or 0):
                await self.close_session(existing["session_id"], "reset")
                existing = None
            scope = recheck

        sess = existing or await self.store.open_session(scope, template)
        # Re-check after open_session in case a concurrent caller opened it or adopted a legacy labeled sandbox.
        if sess.get("label_ids") and existing is None:
            recheck = await self.core.sandbox_scope(call.claims.task_id, list(sess["label_ids"]))
            if not recheck.get("allowed"):
                await self.close_session(sess["session_id"], "revoked" if recheck.get("revoked") else "access_changed")
                raise PermissionError("access changed; this session is closed")
            scope = recheck
        return scope, sess

    @asynccontextmanager
    async def use(
        self, call: Call, tool: str, *, kind: str = "use", template: str = "python"
    ) -> AsyncIterator[SessionLease]:
        """Validate access, ensure a running sandbox for this session, hold a renewing lease for the call."""
        async with self.store.one_connection():
            scope, sess = await self._resolve_scope(call, template=template)
            sess, sb, lease = await self._acquire_lease(call, scope, sess, kind, tool, template)
            notice = await self._take_notice(sess, call.claims.root_task)
            held = SessionLease(session=sess, sandbox=sb, scope=scope, lease=lease, notice=notice)
            renewer = asyncio.create_task(self._renew_loop(lease["lease_id"]))
            try:
                yield held
            finally:
                renewer.cancel()
                with contextlib.suppress(asyncio.CancelledError):
                    await renewer
                with contextlib.suppress(Exception):
                    await self.store.give_back(lease)

    async def _renew_loop(self, lease_id: str) -> None:
        interval = max(1.0, self.limits.lease_seconds / 3.0)
        while True:
            await asyncio.sleep(interval)
            try:
                ok = await self.store.renew(lease_id, self.limits.lease_seconds)
                if not ok:
                    return
            except Exception:  # noqa: BLE001
                return

    async def _acquire_lease(
        self, call: Call, scope: dict, sess: dict, kind: str, tool: str, template: str
    ) -> tuple[dict, dict, dict]:
        queue_deadline = time.monotonic() + self.limits.queue_wait
        busy_deadline: float | None = None
        last_wait: dict = {}

        while True:
            status, lease = await self.store.take(
                sess["session_id"], kind, call.claims.task_id, tool, self.limits.lease_seconds
            )
            if status == "ok" and lease is not None:
                fresh = await self.store.session(sess["session_id"])
                sb = await self.store.sandbox(fresh["sandbox_id"]) if fresh else None
                if fresh and sb and sb.get("handle"):
                    return fresh, sb, lease
                await self.store.give_back(lease)
                if fresh:
                    await self.store.lose_sandbox(
                        fresh["session_id"],
                        "The sandbox restarted; earlier variables were lost.",
                        sandbox_id=fresh.get("sandbox_id"),
                    )
                    sess = await self.store.session(fresh["session_id"]) or fresh
                continue

            if status == "busy":
                if busy_deadline is None:
                    busy_deadline = time.monotonic() + self.limits.busy_wait
                if time.monotonic() >= busy_deadline:
                    secs = int((lease or {}).get("seconds") or 0)
                    running_tool = (lease or {}).get("tool") or "a step"
                    raise SessionBusy(
                        f"This Python session is busy running {running_tool} ({secs}s so far). "
                        "Wait for it to finish and try again."
                    )
                await asyncio.sleep(0.25)
                continue

            # Session is not currently running: inspect its state and start or wait for it.
            fresh = await self.store.session(sess["session_id"])
            if not fresh or fresh["state"] in ("closing", "closed", "failed"):
                # Re-resolve in case a reset just closed it; fails closed if access was revoked.
                scope, sess = await self._resolve_scope(call, template=template)
                continue
            sess = fresh

            if sess["state"] in ("starting", "saving"):
                if time.monotonic() >= queue_deadline:
                    raise SessionBusy("This Python session is still starting up. Please try again in a moment.")
                await asyncio.sleep(0.25)
                continue

            if sess["state"] in ("waiting", "stopped"):
                act, info = await self.store.begin_start(
                    sess["session_id"], self.holder, self.backend.name, self.limits, self.limits.queue_wait
                )
                if act == "moved":
                    await asyncio.sleep(0.15)
                    continue
                if act == "wait":
                    last_wait = info
                    victim = await self.store.pick_idle(
                        scope["requested_by"],
                        only_own=(info.get("for") == "person"),
                        holder=self.holder,
                        limits=self.limits,
                    )
                    if victim:
                        await self._finish_stop(victim)
                        continue
                    if time.monotonic() >= queue_deadline:
                        raise SessionBusy(self._queue_message(last_wait))
                    await asyncio.sleep(0.4)
                    continue
                # act == "start": we hold the switch_by lock and own `info` (the sandbox row).
                await self._bring_up(sess, info)
                continue

            await asyncio.sleep(0.1)

    @staticmethod
    def _queue_message(wait: dict) -> str:
        reason = wait.get("for")
        place = wait.get("place") or 1
        if reason == "person":
            return (
                "You already have the maximum number of active Python sessions running. "
                "Wait a moment or start fresh on an idle chat, then try again."
            )
        if reason == "background":
            return f"Background Python sessions are currently at capacity (position #{place} in queue). Try again shortly."
        return f"All Python sandboxes are currently in use (position #{place} in queue). Please try again shortly."

    async def _bring_up(self, sess: dict, box: dict) -> None:
        """Create (if not from warm pool), start Python worker (if needed), restore saved files, mark ready."""
        session_id = sess["session_id"]
        sandbox_id = box["sandbox_id"]
        handle: dict | None = box.get("handle") or None
        try:
            if box["status"] == "starting":
                handle = await self.backend.create(sandbox_id, box["template"])
                ok = await self.store.created(sandbox_id, handle)
                if not ok:
                    await self._destroy_box(sandbox_id, handle)
                    return
                await self._start_worker(sandbox_id, handle, gen=1)
            else:
                # Claimed from warm pool: ensure worker is registered (start if missing).
                if not handle:
                    raise RuntimeError("warm sandbox missing handle")
                if not await self.store.worker(sandbox_id):
                    await self._start_worker(sandbox_id, handle, gen=1)

            if sess.get("snapshot_uri") and sess.get("snapshot_sha"):
                try:
                    archive = await self.snapshots.load(sess["snapshot_uri"], sess["snapshot_sha"])
                    await self.backend.unpack(handle, archive)
                except SnapshotMissing:
                    await self.store.set_notice(
                        session_id,
                        "Saved files from the paused session were no longer available; started with a clean workspace.",
                    )

            if not await self.store.started(session_id, self.holder):
                await self._destroy_box(sandbox_id, handle)
        except Exception:
            await self.store.lose_sandbox(session_id, "", sandbox_id=sandbox_id)
            await self._destroy_box(sandbox_id, handle or self.backend.handle_for(sandbox_id))
            raise

    async def _start_worker(self, sandbox_id: str, handle: dict, gen: int) -> dict:
        key = secrets.token_hex(32)
        await self.store.set_worker(sandbox_id, gen, key)
        await self.worker.start(handle, key, gen)
        return {"sandbox_id": sandbox_id, "generation": gen, "control_key": key}

    async def _restart_worker(self, session_id: str, sandbox_id: str, handle: dict) -> dict:
        prev = await self.store.worker(sandbox_id)
        gen = (int(prev["generation"]) if prev else 0) + 1
        await self.backend.stop_processes(handle)
        w = await self._start_worker(sandbox_id, handle, gen)
        await self.store.forget_python(session_id)
        return w

    async def _take_notice(self, sess: dict, root_task_id: str) -> str:
        text = str(sess.get("notice") or "")
        seq = int(sess.get("notice_seq") or 0)
        if not text or seq <= 0:
            return ""
        _, _, seen = await self.store.unrecorded(sess["session_id"], root_task_id)
        if seq > seen:
            await self.store.notice_seen(sess["session_id"], root_task_id, seq)
            return text
        return ""

    # Label & input synchronization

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
        return labels

    async def record_input(
        self, held: SessionLease, artifact_id: str, name: str, path: str, label_ids: list[int]
    ) -> None:
        await self.store.add_input(held.session_id, artifact_id, name, path, label_ids)

    async def sync_reads(self, call: Call, held: SessionLease) -> list[int]:
        """Ensure core's read_log for this task tree contains EVERY label and input that ever entered the session."""
        try:
            missing_labels, missing_inputs, _ = await self.store.unrecorded(held.session_id, call.claims.root_task)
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
        held.session["label_ids"] = list(fresh["label_ids"])
        return list(fresh["label_ids"])

    async def session_inputs(self, session_id: str) -> list[dict]:
        return await self.store.all("select * from sandbox_input where session_id = %s order by at", session_id)

    # Persistent Python execution

    async def run_python(self, call: Call, held: SessionLease, cell: str, cell_ref: str, code: str, timeout: int) -> dict:
        """Run one cell in the session's long-lived Python worker, restarting cleanly if the worker died."""
        notices: list[str] = [held.notice] if held.notice else []
        w = await self.store.worker(held.sandbox_id)
        if not w:
            w = await self._start_worker(held.sandbox_id, held.handle, gen=1)
        try:
            got = await self.worker.run(held.handle, w["control_key"], int(w["generation"]), cell, code, timeout)
        except WorkerBusy:
            raise SessionBusy("This Python session is busy running another step. Wait a moment and try again.") from None
        except WorkerGone:
            # Supervisor died or its socket was tampered with: wipe processes, fresh key/generation, retry once.
            w = await self._restart_worker(held.session_id, held.sandbox_id, held.handle)
            notices.append("Python restarted; variables were lost, files are still there.")
            try:
                got = await self.worker.run(held.handle, w["control_key"], int(w["generation"]), cell, code, timeout)
            except WorkerGone as exc:
                await self.store.lose_sandbox(
                    held.session_id,
                    "The sandbox stopped responding and was replaced; earlier variables were lost.",
                    sandbox_id=held.sandbox_id,
                )
                raise RuntimeError("Python stopped responding; retry to start a clean sandbox") from exc

        if got.get("lost_before"):
            await self.store.forget_python(held.session_id)
            notices.append("Python restarted; variables were lost, files are still there.")

        died = str(got.get("died") or "")
        stopped = str(got.get("stopped") or "")
        if died:
            await self.store.forget_python(held.session_id)
            if stopped == "memory":
                msg = "Python ran out of memory and restarted; variables were lost, files are still there."
            elif stopped == "time":
                msg = "Python timed out and had to be restarted; variables were lost, files are still there."
            else:
                msg = "Python restarted; variables were lost, files are still there."
            notices.append(msg)
            await self.store.set_notice(held.session_id, msg)
            # Mark notice as seen by this root task since we are returning it right now.
            fresh = await self.store.session(held.session_id)
            if fresh:
                await self.store.notice_seen(held.session_id, call.claims.root_task, int(fresh["notice_seq"]))
        else:
            await self.store.add_cell(held.session_id, cell_ref, call.claims.task_id, code, list(got.get("names") or []))

        dedup_notices = list(dict.fromkeys(n for n in notices if n))
        return {
            "exit_code": int(got.get("exit_code", 1)),
            "stdout": str(got.get("stdout") or ""),
            "stderr": str(got.get("stderr") or ""),
            "result": str(got.get("result") or ""),
            "timed_out": stopped == "time",
            "stopped": stopped,
            "died": died,
            "variables": list(got.get("names") or []),
            "cells": int(got.get("cells") or 0),
            "seconds": float(got.get("seconds") or 0.0),
            "notice": " ".join(dedup_notices),
        }

    # Reset, stop, close

    async def reset(self, call: Call, reason: str = "reset") -> dict | None:
        """Close the caller's current conversation session permanently so the next step starts fresh."""
        async with self.store.one_connection():
            scope = await self.core.sandbox_scope(call.claims.task_id, [])
            if not scope.get("allowed"):
                existing = await self.store.find(scope["key"])
                if existing and scope.get("revoked"):
                    await self.close_session(existing["session_id"], "revoked")
                raise PermissionError("access changed; this session is closed")
            existing = await self.store.find(scope["key"])
            if not existing:
                return None
            if existing.get("label_ids"):
                recheck = await self.core.sandbox_scope(call.claims.task_id, list(existing["label_ids"]))
                if not recheck.get("allowed"):
                    await self.close_session(existing["session_id"], "access_changed")
                    raise PermissionError("access changed; this session is closed")
            await self.close_session(existing["session_id"], reason)
            return existing

    async def _finish_stop(self, sess: dict) -> bool:
        """Pack files of a session already in ``state='saving'`` under ``self.holder``, destroy its sandbox, mark stopped."""
        session_id = sess["session_id"]
        sandbox_id = sess.get("sandbox_id")
        if sess.get("background"):
            await self.close_session(session_id, "idle")
            return True
        sb = await self.store.sandbox(sandbox_id) if sandbox_id else None
        handle = sb["handle"] if sb and sb.get("handle") else None
        uri = ""
        try:
            snap: dict | None = None
            kept = 0
            skipped: list[str] = []
            if handle:
                # Stop session Python/processes before archiving so files are quiescent.
                with contextlib.suppress(Exception):
                    await self.backend.stop_processes(handle)
                data, skipped, kept = await self.backend.pack(handle, self.limits.snapshot_max_bytes)
                if kept > 0:
                    uri = self.snapshots.place(sess["space_id"], sess["epoch"], session_id)
                    if not await self.store.pending_snapshot(session_id, self.holder, uri):
                        return False
                    await self.snapshots.save(uri, sess["space_id"], data)
                    snap = {
                        "uri": uri,
                        "sha": digest(data),
                        "bytes": len(data),
                        "files": kept,
                        "left_out": skipped,
                    }
            if kept > 0:
                notice = "Session resumed after an idle pause; your files were restored, but Python restarted so variables were lost."
                if skipped:
                    notice += f" ({len(skipped)} large file(s) could not be saved: {', '.join(skipped[:5])}.)"
            else:
                notice = "Session resumed after an idle pause; Python restarted so variables were lost."

            old_uri = await self.store.stopped(session_id, self.holder, snap, notice)
            if old_uri is None:
                if uri:
                    with contextlib.suppress(Exception):
                        await self.snapshots.delete(uri)
                return False
            if sandbox_id:
                await self._destroy_box(sandbox_id, handle or self.backend.handle_for(sandbox_id))
            if old_uri:
                with contextlib.suppress(Exception):
                    await self.snapshots.delete(old_uri)
            return True
        except Exception as exc:  # noqa: BLE001
            log.warning("saving session %s failed: %s", session_id, exc)
            if uri:
                with contextlib.suppress(Exception):
                    await self.snapshots.delete(uri)
            fails = await self.store.save_failed(session_id, self.holder)
            if fails >= 3:
                await self.store.lose_sandbox(
                    session_id,
                    "Session was paused after failing to save working files; Python restarted.",
                    sandbox_id=sandbox_id,
                )
                if sandbox_id:
                    await self._destroy_box(sandbox_id, handle or self.backend.handle_for(sandbox_id))
            return False

    async def close_session(self, session_id: str, reason: str) -> None:
        """Permanently close a session, destroy its sandbox, and delete any saved snapshots."""
        row = await self.store.begin_close(session_id, reason)
        if not row:
            return
        await self._finalize_closed(row)

    async def _finalize_closed(self, row: dict) -> None:
        sandbox_id = row.get("sandbox_id")
        if sandbox_id:
            sb = await self.store.sandbox(sandbox_id)
            handle = (sb["handle"] if sb and sb.get("handle") else None) or self.backend.handle_for(sandbox_id)
            await self._destroy_box(sandbox_id, handle)
        for uri in (row.get("snapshot_uri"), row.get("snapshot_pending")):
            if uri:
                with contextlib.suppress(Exception):
                    await self.snapshots.delete(uri)
        await self.store.closed(row["session_id"])

    async def _destroy_box(self, sandbox_id: str, handle: dict) -> None:
        await self.store.stopping(sandbox_id)
        try:
            await self.backend.destroy(handle)
        finally:
            await self.store.released(sandbox_id)

    # Periodic upkeep & warm pool

    async def upkeep_once(self) -> dict:
        """One clean-up and warm-pool pass, run by only one replica at a time."""
        summary: dict = {
            "skipped": False,
            "closed_scopes": [],
            "stopped_idle": [],
            "expired": [],
            "destroyed": [],
            "warmed": [],
            "errors": [],
        }
        async with self.store.only_one() as mine:
            if not mine:
                summary["skipped"] = True
                return summary
            async with self.store.one_connection():
                await self.store.drop_dead_leases()

                # 1. Recover stuck starting/saving transitions after a replica crash.
                for sess in await self.store.stuck_switches():
                    try:
                        if sess.get("snapshot_pending"):
                            with contextlib.suppress(Exception):
                                await self.snapshots.delete(sess["snapshot_pending"])
                        await self.store.lose_sandbox(
                            sess["session_id"],
                            "Session recovered after an interruption; Python restarted.",
                            sandbox_id=sess.get("sandbox_id"),
                        )
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"stuck:{sess['session_id']}:{exc}")

                # 2. Finish any sessions stuck in 'closing'.
                for row in await self.store.half_closed():
                    try:
                        await self._finalize_closed(row)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"closing:{row['session_id']}:{exc}")

                # 3. Ask core which open sessions are still alive / not reset.
                open_rows = await self.store.open_sessions()
                for i in range(0, len(open_rows), 200):
                    batch = open_rows[i : i + 200]
                    refs = [
                        {
                            "space_id": r["space_id"],
                            "epoch": r["epoch"],
                            "thread_root_id": r.get("thread_root_id"),
                            "root_task_id": r.get("root_task_id"),
                            "background": bool(r.get("background")),
                        }
                        for r in batch
                    ]
                    try:
                        checked = await self.core.check_sandbox_scopes(refs)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"scopes:{exc}")
                        break
                    for sess, status in zip(batch, checked, strict=False):
                        if not status.get("alive"):
                            await self.close_session(sess["session_id"], "ended")
                            summary["closed_scopes"].append(sess["session_id"])
                        elif int(status.get("reset_marker") or 0) > int(sess.get("reset_marker") or 0):
                            await self.close_session(sess["session_id"], "reset")
                            summary["closed_scopes"].append(sess["session_id"])

                # 4. Stop idle or over-age running sessions.
                for sess in await self.store.unused(self.limits):
                    sid = sess["session_id"]
                    try:
                        if sess.get("background"):
                            await self.close_session(sid, "idle")
                            summary["stopped_idle"].append(sid)
                            continue
                        sb = await self.store.sandbox(sess.get("sandbox_id"))
                        if sb and sb.get("handle") and not sess.get("too_old") and not sess.get("job_over"):
                            running = await self.backend.jobs_running(sb["handle"])
                            if running != bool(sess.get("has_jobs")):
                                await self.store.set_jobs(sid, running)
                            if running:
                                continue
                        claimed = await self.store.begin_stop(sid, self.holder, self.limits.switch_seconds)
                        if claimed and await self._finish_stop(claimed):
                            summary["stopped_idle"].append(sid)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"idle:{sid}:{exc}")

                # 5. Expire stopped sessions past retention_days (deletes snapshots).
                for sess in await self.store.expired(self.limits):
                    try:
                        await self.close_session(sess["session_id"], "expired")
                        summary["expired"].append(sess["session_id"])
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"expired:{sess['session_id']}:{exc}")

                # 6. Legacy sandboxes without a session row (pre-0003).
                for sb in await self.store.without_session():
                    try:
                        if sb.get("space_id") is not None and sb.get("epoch") is not None:
                            ep = await self.core.epoch(sb["space_id"], sb["epoch"], max_age=0)
                            if ep.ended:
                                await self._destroy_box(
                                    sb["sandbox_id"], sb.get("handle") or self.backend.handle_for(sb["sandbox_id"])
                                )
                                summary["destroyed"].append(sb["sandbox_id"])
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"legacy:{sb['sandbox_id']}:{exc}")

                # 7. Destroy surplus clean warm sandboxes and any stopping/stale sandboxes.
                seen_destroy: set[str] = set()
                for sb in [*(await self.store.surplus_clean(self.limits)), *(await self.store.to_destroy(self.limits))]:
                    sbid = sb["sandbox_id"]
                    if sbid in seen_destroy:
                        continue
                    seen_destroy.add(sbid)
                    try:
                        handle = sb.get("handle") or self.backend.handle_for(sbid)
                        await self._destroy_box(sbid, handle)
                        summary["destroyed"].append(sbid)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"destroy:{sbid}:{exc}")

                # 8. Refill the clean warm pool.
                for _ in range(max(0, self.limits.pool_size)):
                    box = await self.store.reserve_clean(self.backend.name, "python", self.limits)
                    if not box:
                        break
                    sbid = box["sandbox_id"]
                    handle: dict | None = None
                    try:
                        handle = await self.backend.create(sbid, box["template"])
                        await self._start_worker(sbid, handle, gen=1)
                        if await self.store.created(sbid, handle, ready=True):
                            summary["warmed"].append(sbid)
                        else:
                            await self._destroy_box(sbid, handle)
                    except Exception as exc:  # noqa: BLE001
                        summary["errors"].append(f"warm:{sbid}:{exc}")
                        await self._destroy_box(sbid, handle or self.backend.handle_for(sbid))
                        break
        return summary

    async def upkeep_loop(self) -> None:
        while True:
            try:
                await self.upkeep_once()
            except asyncio.CancelledError:
                raise
            except Exception as exc:  # noqa: BLE001
                log.warning("upkeep round failed: %s", exc)
            await asyncio.sleep(max(1.0, self.limits.upkeep_seconds))
