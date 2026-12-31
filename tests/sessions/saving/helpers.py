"""Forced durability, crash, eviction, mid-step save, failure, multi-replica, and security tests for immediate saves."""

from __future__ import annotations

import asyncio
import contextlib
import json
import shutil
from pathlib import Path
from urllib.parse import urlparse

import httpx
from mcp import Client
from mcp.client.streamable_http import streamable_http_client
from sandbox_mcp.backends.local.backend import LocalBackend
from sandbox_mcp.snapshots.store import SnapshotStore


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


def _new_room(core: httpx.Client, session_url: str, members=("ben",), name="Durability Room") -> str:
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


def _snap_files(snaps: SnapshotStore) -> list[Path]:
    root = Path(urlparse(snaps.base).path)
    if not root.exists():
        return []
    return sorted(p for p in root.rglob("*") if p.is_file())


async def _force_kill_sandbox(backend: LocalBackend, sandbox_id: str) -> None:
    """Hard-kill all processes in the sandbox and delete its directory immediately (no idle stop)."""
    handle = backend.handle_for(sandbox_id)
    with contextlib.suppress(Exception):
        await backend.stop_processes(handle)
    box_dir = Path(handle["work"]).parent
    await asyncio.to_thread(shutil.rmtree, box_dir, True)
    assert not box_dir.exists()
