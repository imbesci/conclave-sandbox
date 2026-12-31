"""Hardening tests for conclave-sandbox sessions, Kubernetes exec, storage durability, and worker containment."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import time

import httpx
from conclave_mcp_kit import ArtifactStore
from mcp import Client
from mcp.client.streamable_http import streamable_http_client
from sandbox_mcp.backends.local.backend import LocalBackend


async def _call(
    core: httpx.Client, broker_url: str, sandbox_url: str, task_id: str, name: str, args: dict | None = None
):
    r = core.post(f"{broker_url}/v1/task-tokens", json={"task_id": task_id, "tool": f"sandbox.{name}"})
    assert r.status_code == 200, r.text
    async with (
        httpx.AsyncClient(headers={"Authorization": f"Bearer {r.json()['token']}"}, timeout=90) as http,
        Client(streamable_http_client(f"{sandbox_url}/mcp", http_client=http)) as client,
    ):
        return await client.call_tool(name, args or {})


def _payload(result) -> dict:
    return json.loads(result.content[0].text)["items"][0]


def _text(result) -> str:
    return "".join(getattr(c, "text", "") for c in result.content)


def _new_room(core: httpx.Client, session_url: str, members=("ben",), name="Hardening Room") -> str:
    r = core.post(
        f"{session_url}/v1/spaces",
        json={"kind": "private", "name": name, "created_by": "ana", "members": list(members)},
    )
    r.raise_for_status()
    return r.json()["space_id"]


def _new_task(core: httpx.Client, session_url: str, space: str, who: str = "ana", **extra) -> str:
    r = core.post(
        f"{session_url}/v1/tasks",
        json={"space_id": space, "requested_by": who, "agent_role": "analyst", **extra},
    )
    r.raise_for_status()
    return r.json()["task_id"]


async def _artifact(
    core: httpx.Client,
    session_url: str,
    space: str,
    epoch: int,
    label_ids: list[int],
    name: str,
    data: bytes,
    kind: str = "csv",
) -> str:
    uri = await ArtifactStore().put(space, epoch, name, data)
    r = core.post(
        f"{session_url}/v1/artifacts",
        json={
            "space_id": space,
            "epoch": epoch,
            "label_ids": label_ids,
            "uri": uri,
            "kind": kind,
            "name": name,
        },
    )
    r.raise_for_status()
    return r.json()["artifact_id"]


def _pid_alive(pid: int) -> bool:
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True


def _spawn_sandbox_server(
    *,
    port: int,
    state_url: str,
    root: str,
    snap_dir: str,
    quiet_seconds: float,
    upkeep_seconds: float,
    pool_size: int = 0,
    container_semantics: bool = False,
) -> subprocess.Popen:
    env = {
        **os.environ,
        "PORT": str(port),
        "SANDBOX_DB_URL": state_url,
        "CONCLAVE_SANDBOX_BACKEND": "local",
        "CONCLAVE_SANDBOX_ROOT": root,
        "CONCLAVE_SNAPSHOT_BASE": f"file://{snap_dir}/sandbox-snapshots",
        "CONCLAVE_SANDBOX_POOL_SIZE": str(pool_size),
        "CONCLAVE_SANDBOX_SUPERVISOR_QUIET_SECONDS": str(quiet_seconds),
        "CONCLAVE_SANDBOX_UPKEEP_SECONDS": str(upkeep_seconds),
    }
    if container_semantics:
        boot = (
            "import os, uvicorn\n"
            "from sandbox_mcp.backends.local.backend import LocalBackend\n"
            "from sandbox_mcp.server import create, http_app\n"
            "class ContainerSimBackend(LocalBackend):\n"
            "    def runner_config(self, handle):\n"
            "        cfg = super().runner_config(handle)\n"
            "        cfg.pop('cleanup_dir', None)\n"
            "        cfg['cleanup_work'] = True\n"
            "        return cfg\n"
            "b = ContainerSimBackend(os.environ['CONCLAVE_SANDBOX_ROOT'])\n"
            "uvicorn.run(http_app(create(backend=b)), host='127.0.0.1', port=int(os.environ['PORT']))\n"
        )
        cmd = [sys.executable, "-c", boot]
    else:
        cmd = [sys.executable, "-m", "sandbox_mcp"]
    proc = subprocess.Popen(
        cmd,
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    deadline = time.monotonic() + 20.0
    while time.monotonic() < deadline:
        if proc.poll() is not None:
            out, err = proc.communicate(timeout=2)
            raise RuntimeError(f"sandbox-mcp exited early: {out.decode()} {err.decode()}")
        try:
            r = httpx.get(f"http://127.0.0.1:{port}/healthz", timeout=1.0)
            if r.status_code == 200:
                return proc
        except httpx.HTTPError:
            pass
        time.sleep(0.1)
    proc.kill()
    proc.wait(timeout=5)
    raise RuntimeError("sandbox-mcp did not become healthy in time")


class _ContainerSemanticsBackend(LocalBackend):
    """Models DockerBackend / KubernetesBackend supervisor cleanup: sets `cleanup_work=True` (no `cleanup_dir`),
    so when the supervisor self-quits after `supervisor_quiet_seconds`, `/work` is emptied while the container
    itself remains alive (`alive(handle) == True`)."""

    def runner_config(self, handle: dict) -> dict:
        cfg = super().runner_config(handle)
        cfg.pop("cleanup_dir", None)
        cfg["cleanup_work"] = True
        return cfg
