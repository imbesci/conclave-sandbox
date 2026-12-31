from __future__ import annotations

import contextlib
import json
import os
import shlex
from abc import ABC, abstractmethod
from typing import Any

from sandbox_mcp.backends.base.background_jobs import BackgroundJobs
from sandbox_mcp.backends.base.file_transfers import FileTransfers
from sandbox_mcp.backends.base.limits import KEEP_BYTES, KILLED, WORKDIR
from sandbox_mcp.backends.base.prebaked import (
    _FS_PREBAKED_BOOTSTRAP,
    _PREBAKED_MISMATCH_EXIT,
    _fs_ops_source,
    _prebaked_dir,
    _sandbox_latch_key,
    _set_bounded_latch,
)
from sandbox_mcp.backends.base.remote_scripts import _FS_BOOTSTRAP, _LIMITED
from sandbox_mcp.backends.base.results import ExecResult
from sandbox_mcp.backends.base.snapshot_transfers import SnapshotTransfers


class Backend(FileTransfers, SnapshotTransfers, BackgroundJobs, ABC):
    name: str
    memory_mb = int(os.environ.get("CONCLAVE_SANDBOX_PYTHON_MEMORY_MB", "1500"))

    @abstractmethod
    async def create(self, sandbox_id: str, template: str) -> dict:
        """Start a sandbox; return a handle (JSON) used for every later call."""

    @abstractmethod
    async def run(
        self,
        handle: dict,
        script: str,
        timeout: int,
        stdin: str | None = None,
        *,
        trusted: bool = False,
        cpu_seconds: int | None = None,
    ) -> ExecResult:
        """Run ``sh -c script`` in the work folder as the sandbox user, killed after ``timeout`` seconds.

        ``cpu_seconds`` is for commands that leave something running; by default the time limit covers it.

        ``trusted`` is only for our own supervisor and its client, never for anything a person or an agent wrote. In a
        container it changes nothing; the local backend runs them outside the profile that confines session code.
        """

    async def _run_fs_op_raw(
        self,
        handle: dict,
        op: str,
        args: dict[str, Any],
        *,
        timeout: int = 120,
        trusted: bool = False,
        cpu_seconds: int | None = None,
    ) -> ExecResult:
        """Execute one ``fs_ops.dispatch_remote`` operation isolated (``-I``) with exact-byte-length stdin.

        When ``CONCLAVE_SANDBOX_PREBAKED_DIR`` is explicitly configured, verifies ``st_uid == 0`` and hashes the
        actual ``fs_ops.py`` bytes before ``exec``-ing them (skipping the 31 KB stdin transfer) with per-sandbox
        latching and automatic fallback to stdin shipping.
        """
        src, src_bytes, src_sha = _fs_ops_source()
        payload = json.dumps(args, separators=(",", ":"))
        payload_bytes = len(payload.encode("utf-8"))
        prebaked_path = _prebaked_dir()
        latch_map: dict[str, bool] = getattr(self, "_prebaked_fs_latch", None)
        if latch_map is None:
            latch_map = {}
            self._prebaked_fs_latch = latch_map
        sbx_key = _sandbox_latch_key(handle)
        prebaked_ok = latch_map.get(sbx_key) if sbx_key else None
        try_prebaked = (
            bool(prebaked_path)
            and os.environ.get("CONCLAVE_SANDBOX_PREBAKED_DISABLE") != "1"
            and prebaked_ok is not False
        )
        if try_prebaked:
            pb_script = (
                f"{shlex.quote(self.python())} -I -c {shlex.quote(_FS_PREBAKED_BOOTSTRAP)} "
                f"{shlex.quote(prebaked_path)} {shlex.quote(src_sha)} {payload_bytes} {shlex.quote(op)}"
            )
            r = await self.run(
                handle, pb_script, timeout=timeout, stdin=payload, trusted=trusted, cpu_seconds=cpu_seconds
            )
            if r.exit_code != _PREBAKED_MISMATCH_EXIT:
                if prebaked_ok is None and r.exit_code == 0:
                    _set_bounded_latch(latch_map, sbx_key, True)
                return r
            _set_bounded_latch(latch_map, sbx_key, False)
        script = (
            f"{shlex.quote(self.python())} -I -c {shlex.quote(_FS_BOOTSTRAP)} "
            f"{src_bytes} {payload_bytes} {shlex.quote(op)}"
        )
        return await self.run(
            handle, script, timeout=timeout, stdin=src + payload, trusted=trusted, cpu_seconds=cpu_seconds
        )

    async def run_command(self, handle: dict, command: str, timeout: int) -> ExecResult:
        """Run a person's or an agent's shell command, keeping only the start and the end of what it prints."""
        args = " ".join(shlex.quote(a) for a in (_LIMITED, command, str(timeout), str(KEEP_BYTES)))
        r = await self.run(handle, f"exec {shlex.quote(self.python())} -I -S -c {args}", timeout + 5)
        r.timed_out = r.timed_out or r.exit_code in KILLED
        return r

    @abstractmethod
    async def destroy(self, handle: dict) -> None:
        """Stop everything in the sandbox and delete it with its files. Fine to call twice."""

    @abstractmethod
    def handle_for(self, sandbox_id: str) -> dict:
        """Enough of a handle to destroy a sandbox whose creation never finished."""

    async def alive(self, handle: dict) -> bool:
        """Whether this sandbox (directory, container, or pod) is still alive and ready."""
        return True

    def owns(self, handle: dict) -> bool:
        """Whether this backend instance can reach and manage ``handle`` (always True for shared backends)."""
        return True

    async def write_workspace_mark(self, handle: dict, mark: str) -> None:
        """Write the per-sandbox workspace identity marker into ``/work/.conclave/workspace_mark`` (read-only)."""
        r = await self._run_fs_op_raw(handle, "write_mark", {"mark": mark}, timeout=30, trusted=True)
        if r.exit_code != 0:
            raise RuntimeError(f"failed to write workspace marker: {r.stderr.strip()[:300]}")

    async def check_workspace_mark(self, handle: dict, expected_mark: str) -> bool:
        """True iff the supervisor did not self-terminate (``ended`` absent) AND the workspace marker matches."""
        r = await self._run_fs_op_raw(
            handle,
            "check_mark",
            {"ctl": self.control_dir(handle), "expected": expected_mark or ""},
            timeout=15,
            trusted=True,
        )
        if r.timed_out:
            raise TimeoutError("workspace mark check timed out")
        if r.exit_code == 0:
            raw_out = r.stdout.strip()
            verdict: str | None = raw_out if raw_out in ("ok", "bad", "ended") else None
            if verdict is None and raw_out.startswith("{"):
                with contextlib.suppress(ValueError, AttributeError):
                    verdict = json.loads(raw_out).get("verdict")
            if verdict == "ok":
                return True
            if verdict in ("bad", "ended"):
                return False
        raise RuntimeError(
            f"workspace mark check indeterminate (exit {r.exit_code}): {r.stderr.strip()[:200]}"
        )

    def control_dir(self, handle: dict) -> str:
        return "/tmp/.conclave"

    def work_dir(self, handle: dict) -> str:
        return WORKDIR

    def python(self) -> str:
        return "python3"

    def runner_config(self, handle: dict) -> dict:
        """What the supervisor needs to know to start session code confined the way this backend confines it."""
        return {"memory_mb": self.memory_mb}

    async def list_sandboxes(self) -> list[tuple[str, dict]]:
        """Return ``(sandbox_id, handle)`` pairs currently present on the backend, for startup orphan sweep."""
        return []

    async def stop_processes(self, handle: dict) -> None:
        """Kill every session process in the sandbox, so that a new supervisor starts with nobody watching."""
        for _ in range(5):
            r = await self._run_fs_op_raw(handle, "stop_processes", {}, timeout=20, trusted=True)
            if r.exit_code == 0:
                with contextlib.suppress(ValueError):
                    if json.loads(r.stdout).get("left") == 0:
                        return
        raise RuntimeError("could not stop everything in the sandbox")
