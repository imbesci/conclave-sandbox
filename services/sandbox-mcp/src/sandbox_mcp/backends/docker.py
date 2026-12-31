"""Docker backend: one locked-down container per sandbox, for a single host or a self-managed runner.

No network, read-only root, all capabilities dropped, no privilege escalation, capped memory, CPU and
processes, a non-root user, and /work on a size-limited tmpfs.
"""

from __future__ import annotations

import asyncio
import contextlib
import logging
import os

from sandbox_mcp.backends.base.backend import Backend
from sandbox_mcp.backends.base.limits import TOO_MUCH, WORKDIR
from sandbox_mcp.backends.base.paths import ExecHandshakeError
from sandbox_mcp.backends.base.results import ExecResult, collect

log = logging.getLogger("conclave.sandbox.docker")


class DockerBackend(Backend):
    name = "docker"

    def __init__(self, image: str | None = None, docker: str = "docker") -> None:
        self.image = image or os.environ.get("CONCLAVE_EXECUTOR_IMAGE", "conclave-executor:latest")
        self.docker = docker

    async def _docker(self, *args: str, stdin: str | None = None, timeout: int = 60) -> ExecResult:
        proc = await asyncio.create_subprocess_exec(
            self.docker,
            *args,
            stdin=asyncio.subprocess.PIPE if stdin is not None else asyncio.subprocess.DEVNULL,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
        )

        def kill() -> None:
            with contextlib.suppress(ProcessLookupError):
                proc.kill()

        out, err, cut = await collect(proc, stdin, timeout + 10, kill)
        if cut == "size":
            return ExecResult(1, "", TOO_MUCH)
        if cut:
            return ExecResult(-9, out.decode(errors="replace"), err.decode(errors="replace"), timed_out=True)
        return ExecResult(proc.returncode or 0, out.decode(errors="replace"), err.decode(errors="replace"))

    async def create(self, sandbox_id: str, template: str) -> dict:
        name = f"conclave-sbx-{sandbox_id}"
        r = await self._docker(
            "run",
            "-d",
            "--init",
            "--name",
            name,
            "--label",
            f"conclave.sandbox={sandbox_id}",
            "--network",
            "none",
            "--read-only",
            "--tmpfs",
            "/tmp:rw,size=256m",
            "--tmpfs",
            f"{WORKDIR}:rw,exec,size=2g,uid=10001,gid=10001",
            "--user",
            "10001:10001",
            "--workdir",
            WORKDIR,
            "--cap-drop",
            "ALL",
            "--security-opt",
            "no-new-privileges",
            "--pids-limit",
            "256",
            "--memory",
            "2g",
            "--cpus",
            "1",
            self.image,
            "sleep",
            "infinity",
        )
        if r.exit_code != 0:
            raise RuntimeError(f"docker run failed: {r.stderr.strip()[:300]}")
        return {"container": name}

    def handle_for(self, sandbox_id: str) -> dict:
        return {"container": f"conclave-sbx-{sandbox_id}"}

    def runner_config(self, handle: dict) -> dict:
        return {**super().runner_config(handle), "cleanup_work": True, "own_pids": True}

    async def list_sandboxes(self) -> list[tuple[str, dict]]:
        r = await self._docker(
            "ps",
            "-a",
            "--filter",
            "label=conclave.sandbox",
            "--format",
            '{{.Label "conclave.sandbox"}}\t{{.Names}}',
            timeout=15,
        )
        if r.exit_code != 0:
            return []
        out: list[tuple[str, dict]] = []
        for line in r.stdout.splitlines():
            sbx_id, _, name = line.partition("\t")
            if sbx_id.strip() and name.strip():
                out.append((sbx_id.strip(), {"container": name.strip()}))
        return out

    async def alive(self, handle: dict) -> bool:
        cid = handle.get("container") if isinstance(handle, dict) else None
        if not cid:
            return False
        r = await self._docker("inspect", "-f", "{{.State.Running}}", cid, timeout=15)
        if r.timed_out:
            raise TimeoutError(f"docker inspect timed out for {cid}")
        if r.exit_code == 0:
            state = r.stdout.strip().lower()
            if state == "true":
                return True
            if state == "false":
                return False
            raise RuntimeError(f"unexpected docker inspect state for {cid}: {state[:100]}")
        err = r.stderr.lower()
        if "no such object" in err or "no such container" in err:
            return False
        raise RuntimeError(f"docker inspect failed for {cid}: {r.stderr.strip()[:200]}")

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
        args = ["exec", "-w", WORKDIR]
        if stdin is not None:
            args.append("-i")
        args += [handle["container"], "timeout", "-s", "KILL", str(timeout), "sh", "-c", script]
        r = await self._docker(*args, stdin=stdin, timeout=timeout)
        if r.exit_code != 0 and not r.stdout:
            err_l = r.stderr.lower()
            if "no such container" in err_l or "is not running" in err_l:
                still_running: bool | None = None
                with contextlib.suppress(Exception):
                    still_running = await self.alive(handle)
                if still_running is False:
                    log.warning("docker exec failed before command start: %s", r.stderr.strip()[:200])
                    raise ExecHandshakeError("sandbox exec handshake failed")
        if r.exit_code == 137:
            r.timed_out = True
        return r

    async def destroy(self, handle: dict) -> None:
        r = await self._docker("rm", "-f", handle["container"])
        if r.exit_code != 0 and "No such container" not in r.stderr:
            raise RuntimeError(f"docker rm failed: {r.stderr.strip()[:300]}")
