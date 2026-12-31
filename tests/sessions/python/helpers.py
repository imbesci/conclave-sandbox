"""Persistent Python sessions: continuity, isolation, label accumulation, recovery, lifecycle, security, and libraries."""

from __future__ import annotations

import json

import httpx
from conclave_mcp_kit import ArtifactStore
from mcp import Client
from mcp.client.streamable_http import streamable_http_client


async def _call(
    core: httpx.Client, broker_url: str, sandbox_url: str, task_id: str, name: str, args: dict | None = None
):
    r = core.post(f"{broker_url}/v1/task-tokens", json={"task_id": task_id, "tool": f"sandbox.{name}"})
    assert r.status_code == 200, r.text
    async with (
        httpx.AsyncClient(headers={"Authorization": f"Bearer {r.json()['token']}"}, timeout=60) as http,
        Client(streamable_http_client(f"{sandbox_url}/mcp", http_client=http)) as client,
    ):
        return await client.call_tool(name, args or {})


def _payload(result) -> dict:
    return json.loads(result.content[0].text)["items"][0]


def _labels(result) -> set[int]:
    return set(result.meta["conclave"]["label_ids"])


def _text(result) -> str:
    return "".join(getattr(c, "text", "") for c in result.content)


def _new_room(core: httpx.Client, session_url: str, members=("ben",), name="Session Room") -> str:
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
    core: httpx.Client, session_url: str, space: str, epoch: int, label_ids: list[int], name: str, data: bytes
) -> str:
    uri = await ArtifactStore().put(space, epoch, name, data)
    r = core.post(
        f"{session_url}/v1/artifacts",
        json={
            "space_id": space,
            "epoch": epoch,
            "label_ids": label_ids,
            "uri": uri,
            "kind": "csv",
            "name": name,
        },
    )
    r.raise_for_status()
    return r.json()["artifact_id"]
