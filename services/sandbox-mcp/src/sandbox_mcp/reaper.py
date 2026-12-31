"""Shuts down idle sessions (saving their files), closes ended/revoked/expired ones, and refills the clean warm pool.

Runs as a CronJob (in addition to the upkeep loop inside sandbox-mcp). The Agent Sandbox claim also carries a hard
shutdown time, so a sandbox can't outlive its limit even if neither runs.
"""

from __future__ import annotations

import argparse
import asyncio
import json

from conclave_mcp_kit import CoreClient

from .backends import backend_from_env
from .config import Limits
from .sessions import SessionManager
from .snapshots import SnapshotStore
from .store import SandboxStore


async def reap(idle_minutes: float | None = None) -> dict:
    limits = Limits()
    if idle_minutes is not None:
        limits = limits.with_(idle_minutes=idle_minutes)
    manager = SessionManager(
        CoreClient("sandbox-reaper"), backend_from_env(), SandboxStore(), SnapshotStore(), limits=limits
    )
    try:
        return await manager.upkeep_once()
    finally:
        await manager.shutdown()


def main() -> None:
    from conclave_telemetry import setup_telemetry, shutdown_telemetry, start_span

    setup_telemetry("conclave-sandbox-reaper")
    try:
        parser = argparse.ArgumentParser(
            description="Pause idle sessions, close ended ones, and maintain the warm pool"
        )
        parser.add_argument("--idle-minutes", type=float, default=None)
        with start_span("sandbox.reap"):
            print(json.dumps(asyncio.run(reap(parser.parse_args().idle_minutes))))
    finally:
        shutdown_telemetry()
