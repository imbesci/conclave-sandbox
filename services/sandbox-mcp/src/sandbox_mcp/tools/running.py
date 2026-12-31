from __future__ import annotations

import contextlib
import hashlib
import re
import time
import uuid
from typing import Any

from conclave_mcp_kit import CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.sessions.models import SaveReport
from sandbox_mcp.settings import MAX_TIMEOUT
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.results import _redact_evidence_text, out


def _cmd_digest(command: str) -> str:
    return "sha256:" + hashlib.sha256(command.encode()).hexdigest()[:16]


async def _exec_(
    command: str,
    timeout: int,
    background: bool,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    guard,
    sessions,
) -> CallToolResult:
    try:
        call = await guard.check("exec")
        async with sessions.use(call, "exec") as held:
            await sessions.taint(call, held)
            timeout = max(1, min(timeout, MAX_TIMEOUT))
            t0 = time.monotonic()
            if background:
                job_id = f"job_{uuid.uuid4().hex[:10]}"
                await backend.start_job(held.handle, job_id, command)
                await store.set_jobs(held.session_id, True)
                save_report = await sessions.save_workspace(held, interim=True)
                labels = await sessions.sync_reads(call, held)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "exec",
                    {
                        "command_sha256": _cmd_digest(command),
                        "command_bytes": len(command),
                        "job_id": job_id,
                    },
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    core, call, held, labels, {"job_id": job_id, "state": "running"}, save=save_report
                )
            r, save_report = await sessions.run_with_periodic_save(
                held, backend.run_command(held.handle, command, timeout)
            )
            labels = await sessions.sync_reads(call, held)
            await store.event(
                held.sandbox_id,
                held.session_id,
                call.claims.task_id,
                "exec",
                {
                    "command_sha256": _cmd_digest(command),
                    "command_bytes": len(command),
                    "exit_code": r.exit_code,
                    "seconds": round(time.monotonic() - t0, 2),
                    "save_state": save_report.state,
                },
                root_task_id=call.claims.root_task,
            )
            return await out(core, call, held, labels, r.clipped(), save=save_report)
    except PermissionError as exc:
        return refused(exc)
    except SessionBusy as exc:
        return text_result(str(exc), is_error=True)


async def _list_input_files(
    backend: Backend | None, sessions, held, save_report: SaveReport | None
) -> list[str]:
    inputs: list[str] = []
    seen_inputs: set[str] = set()
    with contextlib.suppress(Exception):
        for inp in await sessions.session_inputs(held.session_id):
            p = str(inp.get("path") or inp.get("name") or "")
            if p and not p.startswith(".conclave/") and p not in seen_inputs:
                seen_inputs.add(p)
                inputs.append(p)
    if save_report is not None and save_report.manifest_paths is not None:
        ordered_paths = sorted(
            (
                p
                for p in save_report.manifest_paths
                if p and not p.startswith(".conclave/") and p.count("/") <= 3
            ),
            key=lambda p: (p.count("/"), p),
        )
        for p in ordered_paths:
            if p not in seen_inputs:
                seen_inputs.add(p)
                inputs.append(p)
    else:
        with contextlib.suppress(Exception):
            raw_files = await backend.list_files(held.handle, ".")
            for item in raw_files:
                p = item.get("path") if isinstance(item, dict) else str(item)
                if p and not p.startswith(".conclave/") and p not in seen_inputs:
                    seen_inputs.add(p)
                    inputs.append(p)
    return inputs[:20]


def _cell_evidence(
    code: str,
    res: dict[str, Any],
    session_id: str,
    cell: str,
    cell_ref: str,
    inputs: list[str],
    extra_rx: str,
) -> dict[str, Any]:
    ev_stdout = res["stdout"]
    if res["result"]:
        ev_stdout = f"{ev_stdout.rstrip()}\n=> {res['result']}" if ev_stdout.strip() else res["result"]
    return {
        "kind": "sandbox_cell",
        "title": f"Python cell ({cell_ref})",
        "cell": cell,
        "session_id": session_id,
        "code": _redact_evidence_text(code, 8000, extra_rx),
        "inputs": inputs,
        "stdout": _redact_evidence_text(ev_stdout, 4000, extra_rx),
        "stderr": _redact_evidence_text(res["stderr"], 1500, extra_rx),
        "exit_code": res["exit_code"],
    }


def _cell_answer(res: dict[str, Any], cell_ref: str) -> dict[str, Any]:
    body: dict[str, Any] = {
        "cell_ref": cell_ref,
        "exit_code": res["exit_code"],
        "stdout": res["stdout"],
        "stderr": res["stderr"],
        "timed_out": res["timed_out"],
        "variables": res["variables"],
        "cells": res["cells"],
        "seconds": res["seconds"],
    }
    if res["result"]:
        body["result"] = res["result"]
    return body


async def _python(
    code: str,
    timeout: int,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    guard,
    sessions,
) -> CallToolResult:
    try:
        call = await guard.check("python")
        async with sessions.use(call, "python", kind="run") as held:
            await sessions.taint(call, held)
            cell_ts = f"{int(time.time() * 1000)}_{uuid.uuid4().hex[:6]}"
            cell = f".conclave/cells/{cell_ts}.py"
            cell_ref = f"cell-{cell_ts}"
            res = await sessions.run_python(
                call, held, cell, cell_ref, code, max(1, min(timeout, MAX_TIMEOUT))
            )
            save_report: SaveReport | None = res.get("save")
            labels = await sessions.sync_reads(call, held)
            py_ev_detail: dict[str, Any] = {
                "cell": cell,
                "lines": code.count("\n") + 1,
                "exit_code": res["exit_code"],
                "seconds": res["seconds"],
                "died": res["died"],
            }
            if save_report is not None:
                py_ev_detail["save_state"] = save_report.state
                if save_report.unsaved:
                    py_ev_detail["unsaved_files"] = save_report.unsaved[:10]
            await store.event(
                held.sandbox_id,
                held.session_id,
                call.claims.task_id,
                "python",
                py_ev_detail,
                root_task_id=call.claims.root_task,
            )
            inputs = await _list_input_files(backend, sessions, held, save_report)
            rt_cfg = await core.runtime_config(max_age=2.0)
            extra_rx = str(rt_cfg.get("export_deny_regex") or "")
            return await out(
                core,
                call,
                held,
                labels,
                _cell_answer(res, cell_ref),
                object_ref=cell_ref,
                evidence=_cell_evidence(code, res, held.session_id, cell, cell_ref, inputs, extra_rx),
                notice=res["notice"],
                save=save_report,
            )
    except PermissionError as exc:
        return refused(exc)
    except (SessionBusy, RuntimeError) as exc:
        return text_result(str(exc), is_error=True)


async def _job_status(
    job_id: str, core: CoreClient | None, backend: Backend | None, store: SandboxStore | None, guard, sessions
) -> CallToolResult:
    try:
        call = await guard.check("job_status")
        async with sessions.use(call, "job_status") as held:
            if not re.fullmatch(r"job_[0-9a-f]{10}", job_id):
                return text_result("unknown job", is_error=True)
            status = await backend.job_status(held.handle, job_id)
            still_running = status.get("state") == "running"
            if status.get("state") == "done":
                still_running = await backend.jobs_running(held.handle)
                await store.set_jobs(held.session_id, still_running)
            save_report = await sessions.save_workspace(held, interim=still_running)
            labels = await sessions.sync_reads(call, held)
            return await out(core, call, held, labels, {"job_id": job_id, **status}, save=save_report)
    except PermissionError as exc:
        return refused(exc)
    except SessionBusy as exc:
        return text_result(str(exc), is_error=True)
    except FileNotFoundError:
        return text_result("unknown job", is_error=True)


def add_running_tools(
    server, core: CoreClient | None, backend: Backend | None, store: SandboxStore | None, guard, sessions
) -> None:
    @server.tool(
        name="exec",
        description="Run a shell command in the work folder. background=true starts it and returns a job_id for job_status.",
    )
    async def exec_(command: str, timeout: int = 120, background: bool = False) -> CallToolResult:
        return await _exec_(command, timeout, background, core, backend, store, guard, sessions)

    @server.tool(
        name="python",
        description=(
            "Run Python code in this conversation's persistent Python session. Variables, imports, and data frames "
            "survive between steps and follow-up questions; files stay in the work folder. Installed libraries: "
            "pandas, numpy, pyarrow, duckdb, matplotlib, scipy, statsmodels, numpy_financial, QuantLib, pypdf, "
            "pdfplumber, reportlab, openpyxl, lxml, Extend-HQ Office processors, and pre-installed `conclave_helpers` "
            "(available inside `python` cells via `import conclave_helpers as ch`: `ch.inspect_files()`, `ch.load_table(path)`, "
            "`ch.ExcelReport`, `ch.write_excel(...)`, `ch.save_bar`, `ch.save_line`, `ch.save_waterfall(path, labels, values, totals=[0, -1])` "
            "(`totals`: the bars that are totals and not changes, `[]` if none), `ch.save_fig`). "
            "Prefer 2-3 cohesive scripts using `conclave_helpers` over many small serial cells or hand-coded styling boilerplate."
        ),
    )
    async def python(code: str, timeout: int = 120) -> CallToolResult:
        return await _python(code, timeout, core, backend, store, guard, sessions)

    @server.tool(
        name="job_status",
        description="Check on a background shell job started with exec: its state, exit code and the end of its log.",
    )
    async def job_status(job_id: str) -> CallToolResult:
        return await _job_status(job_id, core, backend, store, guard, sessions)
