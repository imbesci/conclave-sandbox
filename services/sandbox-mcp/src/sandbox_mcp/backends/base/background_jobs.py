from __future__ import annotations

import json

from sandbox_mcp.backends.base.limits import JOB_CPU_SECONDS, MAX_OUTPUT


class BackgroundJobs:
    async def start_job(self, handle: dict, job_id: str, command: str) -> None:
        r = await self._run_fs_op_raw(
            handle,
            "start_job",
            {"job": f".conclave/jobs/{job_id}", "command": command},
            timeout=30,
            cpu_seconds=JOB_CPU_SECONDS,
        )
        if r.exit_code != 0:
            raise RuntimeError(r.stderr.strip()[:300])

    async def _jobs(self, handle: dict, job_id: str = "") -> list[dict]:
        r = await self._run_fs_op_raw(handle, "list_jobs", {"only": job_id, "most": MAX_OUTPUT}, timeout=30)
        try:
            return list(json.loads(r.stdout)["jobs"]) if r.exit_code == 0 else []
        except (ValueError, KeyError):
            return []

    async def job_status(self, handle: dict, job_id: str) -> dict:
        found = await self._jobs(handle, job_id)
        if not found:
            raise FileNotFoundError("unknown job")
        return found[0]

    async def jobs_running(self, handle: dict) -> bool:
        """Whether a command started in the background is still going."""
        return any(j.get("state") == "running" for j in await self._jobs(handle))
