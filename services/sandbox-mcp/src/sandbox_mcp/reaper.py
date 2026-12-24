"""Shuts down sandboxes nobody is using, and any whose epoch was revoked.

Runs as a CronJob. The Agent Sandbox claim also carries a hard shutdown time, so a sandbox can't outlive its
limit even if this never runs.
"""

from __future__ import annotations

import argparse
import asyncio
import json
import logging
import os

from conclave_mcp_kit import CoreClient

from .backends import backend_from_env
from .store import SandboxStore

log = logging.getLogger("conclave.sandbox.reaper")


async def reap(idle_minutes: int) -> dict:
    store, backend, core = SandboxStore(), backend_from_env(), CoreClient("sandbox-reaper")
    idle = {r["sandbox_id"]: r for r in await store.idle(idle_minutes)}
    revoked = {}
    ended = {}
    errors: list[str] = []
    for r in await store.all_active():
        try:
            epoch = await core.epoch(r["space_id"], r["epoch"], max_age=0)
            if epoch.ended:
                if epoch.end_reason == "revocation":
                    revoked[r["sandbox_id"]] = r
                else:
                    ended[r["sandbox_id"]] = r
        except Exception as exc:  # noqa: BLE001 - continue checking remaining sandboxes
            log.warning("reaper epoch check failed for %s: %s", r["sandbox_id"], exc)
            errors.append(f"epoch:{r['sandbox_id']}:{exc}")
    reaped: list[str] = []
    for sid, r in {**idle, **revoked, **ended}.items():
        try:
            if r["handle"]:
                await backend.destroy(r["handle"])
            await store.release(sid)
            reaped.append(sid)
        except Exception as exc:  # noqa: BLE001 - continue reaping remaining sandboxes
            log.warning("reaper destroy/release failed for %s: %s", sid, exc)
            errors.append(f"release:{sid}:{exc}")
    return {
        "idle": sorted(idle),
        "revoked": sorted(revoked),
        "ended": sorted(ended),
        "reaped": sorted(reaped),
        "errors": errors,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Release idle and revoked sandboxes")
    parser.add_argument("--idle-minutes", type=int, default=int(os.environ.get("CONCLAVE_SANDBOX_IDLE_MINUTES", "60")))
    print(json.dumps(asyncio.run(reap(parser.parse_args().idle_minutes))))
