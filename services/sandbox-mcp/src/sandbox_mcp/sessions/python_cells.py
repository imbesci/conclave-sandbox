from __future__ import annotations

import asyncio
import contextlib
import secrets
import time

from conclave_mcp_kit.guard import Call

from sandbox_mcp.backends import ExecHandshakeError
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.sessions.models import SaveReport, SessionLease
from sandbox_mcp.worker import (
    GRACE,
    WorkerBusy,
    WorkerCut,
    WorkerEnded,
    WorkerGone,
    WorkerUnreachable,
    WorkerWorkspaceLost,
)


class PythonCells:
    async def session_inputs(self, session_id: str) -> list[dict]:
        return await self.store.all(
            "select * from sandbox_input where session_id = %s order by at", session_id
        )

    async def run_python(
        self, call: Call, held: SessionLease, cell: str, cell_ref: str, code: str, timeout: int
    ) -> dict:
        """Run one cell in the session's long-lived Python worker, saving periodically and at step end."""
        notices: list[str] = [held.notice] if held.notice else []
        w = held.worker or await self.store.worker(held.sandbox_id)
        expected_mark = str((w or {}).get("workspace_mark") or "")
        if not w:
            expected_mark = secrets.token_hex(16)
            await self.backend.write_workspace_mark(held.handle, expected_mark)
            w = await self._start_worker(held.sandbox_id, held.handle, gen=1, ws_mark=expected_mark)
            held.worker = w

        for attempt in range(2):
            try:
                got, save_report = await self.run_with_periodic_save(
                    held,
                    self.worker.run(held.handle, w["control_key"], int(w["generation"]), cell, code, timeout),
                    on_cancel=lambda _w=w: self.worker.interrupt(
                        held.handle, _w["control_key"], int(_w["generation"]), cell
                    ),
                )
                self._note_healthy(held.sandbox_id)
                return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
            except WorkerBusy:
                raise SessionBusy(
                    "This Python session is busy running another step. Wait a moment and try again."
                ) from None
            except (WorkerGone, ExecHandshakeError) as exc:
                self._clear_healthy(held.sandbox_id)
                was_cached = held.health_cached
                held.health_cached = False

                pre_handoff = isinstance(exc, (WorkerEnded, WorkerWorkspaceLost, ExecHandshakeError)) or (
                    isinstance(exc, WorkerGone) and not isinstance(exc, WorkerCut)
                )
                probed_state: str | None = None
                if attempt == 0 and was_cached and pre_handoff:
                    if isinstance(exc, (WorkerEnded, WorkerWorkspaceLost)):
                        is_dead = True
                    else:
                        probed_state, _ = await self._probe_alive_and_mark(held.handle, expected_mark)
                        if probed_state == "unknown":
                            if not await self._handle_unknown_health(held.sandbox_id):
                                raise SessionBusy(
                                    "This Python session is temporarily unreachable; please try again in a moment."
                                ) from None
                            is_dead = True
                        else:
                            is_dead = probed_state != "healthy"
                    if is_dead:
                        w = await self._recover_dead_cached_sandbox(call, held, notices)
                        expected_mark = str((w or {}).get("workspace_mark") or "")
                        continue

                if isinstance(exc, (WorkerEnded, WorkerWorkspaceLost)):
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    with contextlib.suppress(Exception):
                        await self._destroy_box(held.sandbox_id, held.handle)
                    raise RuntimeError(
                        "Sandbox was lost during execution; retry to restore saved files in a clean sandbox"
                    ) from None

                if probed_state is None:
                    probed_state, _ = await self._probe_alive_and_mark(held.handle, expected_mark)
                    if probed_state == "unknown":
                        if not await self._handle_unknown_health(held.sandbox_id):
                            raise SessionBusy(
                                "This Python session is temporarily unreachable; please try again in a moment."
                            ) from None
                        probed_state = "dead"
                if probed_state != "healthy":
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    with contextlib.suppress(Exception):
                        await self._destroy_box(held.sandbox_id, held.handle)
                    raise RuntimeError(
                        "Sandbox was lost during execution; retry to restore saved files in a clean sandbox"
                    ) from None

                if isinstance(exc, ExecHandshakeError):
                    raise SessionBusy(
                        "This Python session is temporarily unreachable; please try again in a moment."
                    ) from None

                gone = exc
                after = (
                    await self._after_cut(held.handle, w, cell)
                    if isinstance(gone, WorkerCut)
                    else "not_started"
                )
                if isinstance(after, dict):
                    got, save_report = after, await self.save_workspace(held, interim=False)
                    return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
                try:
                    w = await self._restart_worker(
                        held.session_id, held.sandbox_id, held.handle, ws_mark=expected_mark
                    )
                    held.worker = w
                except (OSError, RuntimeError, WorkerGone) as exc2:
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    with contextlib.suppress(Exception):
                        await self._destroy_box(held.sandbox_id, held.handle)
                    raise RuntimeError(
                        "Sandbox was lost during execution; retry to restore saved files in a clean sandbox"
                    ) from exc2
                notices.append("Python restarted; variables were lost, files are still there.")
                if after == "started":
                    got = {
                        "exit_code": 1,
                        "died": "connection",
                        "stopped": "connection",
                        "stderr": "Python stopped in the middle of this step, so there is no output. The step may have run in part and was "
                        "not run again. Check the files it writes before you repeat it.",
                    }
                    save_report = await self.save_workspace(held, interim=False)
                    return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
                try:
                    got, save_report = await self.run_with_periodic_save(
                        held,
                        self.worker.run(
                            held.handle, w["control_key"], int(w["generation"]), cell, code, timeout
                        ),
                        on_cancel=lambda _w=w: self.worker.interrupt(
                            held.handle, _w["control_key"], int(_w["generation"]), cell
                        ),
                    )
                    self._note_healthy(held.sandbox_id)
                except WorkerCut:
                    after2 = await self._after_cut(held.handle, w, cell)
                    if isinstance(after2, dict):
                        got, save_report = after2, await self.save_workspace(held, interim=False)
                        return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    raise RuntimeError("Python stopped responding; retry to start a clean sandbox") from None
                except (WorkerGone, ExecHandshakeError, OSError) as exc2:
                    fresh = await self.store.session(held.session_id) or held.session
                    await self.store.lose_sandbox(
                        held.session_id,
                        self._lost_sandbox_notice(fresh),
                        sandbox_id=held.sandbox_id,
                    )
                    raise RuntimeError("Python stopped responding; retry to start a clean sandbox") from exc2
                return await self._finish_cell(call, held, cell_ref, code, got, save_report, notices)
        raise RuntimeError("Python stopped responding; retry to start a clean sandbox")

    async def _after_cut(self, handle: dict, w: dict, cell: str) -> dict | str:
        """What became of a step whose connection was cut: its reply, or "not_started", or "started" when nobody knows."""
        key, gen = str(w["control_key"]), int(w["generation"])
        deadline = time.monotonic() + GRACE + 20
        poll_delay = 0.05
        while time.monotonic() < deadline:
            try:
                last = await self.worker.last(handle, key, gen)
            except (WorkerUnreachable, ExecHandshakeError):
                await asyncio.sleep(min(0.5, poll_delay * 2.0))
                poll_delay = min(0.25, poll_delay * 1.5)
                continue
            except WorkerGone:
                return "started"
            if "last_cell" not in last:
                return "started"
            if last["last_cell"] != cell:
                return "not_started"
            if last.get("reply"):
                reply = dict(last["reply"])
                if reply.get("stopped") == "asked":
                    reply["stopped"] = "connection"
                    reply["stderr"] = (
                        str(reply.get("stderr") or "").rstrip()
                        + "\nThe connection to Python was lost, which stopped this step part-way. Variables and files are still there. "
                        "Check what it already did before you repeat it."
                    ).lstrip()
                return reply
            with contextlib.suppress(WorkerGone, WorkerUnreachable, ExecHandshakeError):
                await self.worker.interrupt(handle, key, gen, cell)
            await asyncio.sleep(poll_delay)
            poll_delay = min(0.25, poll_delay * 1.5)
        return "started"

    async def _finish_cell(
        self,
        call: Call,
        held: SessionLease,
        cell_ref: str,
        code: str,
        got: dict,
        save_report: SaveReport,
        notices: list[str],
    ) -> dict:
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
            fresh = await self.store.session(held.session_id)
            if fresh:
                await self.store.notice_seen(held.session_id, call.claims.root_task, int(fresh["notice_seq"]))
        else:
            await self.store.add_cell(
                held.session_id, cell_ref, call.claims.task_id, code, list(got.get("names") or [])
            )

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
            "save": save_report,
        }
