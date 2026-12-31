"""Talks to a session's Python. See ``py_worker`` for what runs on the other side."""

from __future__ import annotations

import json
import os
import secrets
import shlex
from functools import lru_cache

from sandbox_mcp.backends import Backend
from sandbox_mcp.py_worker import messages
from sandbox_mcp.shipped_source import shipped_source

GRACE = 5
PREWARM = [m for m in os.environ.get("CONCLAVE_SANDBOX_PREWARM", "numpy,pandas").split(",") if m]

_BOOT = (
    "import json,sys;n=int(sys.argv[1]);chunks=[];g=0\n"
    "while g<n:\n"
    " p=sys.stdin.buffer.read(n-g)\n"
    " if not p:break\n"
    " chunks.append(p);g+=len(p)\n"
    "c=json.loads(b''.join(chunks));"
    "g={'__name__':'conclave_supervisor'};exec(compile(c['code'],'<conclave>','exec'),g);g['supervisor_main'](c)"
)


class WorkerGone(Exception):
    """Nothing that knows the key answered: the supervisor died, or something else is in its place."""


class WorkerEnded(WorkerGone):
    """The supervisor ended itself (e.g. quiet timeout); this sandbox is finished and must never be reused."""


class WorkerWorkspaceLost(WorkerGone):
    """The supervisor reported that the sandbox workspace marker is missing or tampered before running the cell."""


class WorkerCut(WorkerGone):
    """The work was handed over and no answer came back: it may have run, wholly or in part. Never just run it again."""


class WorkerUnreachable(Exception):
    """The exec probe timed out or failed transiently before getting a definite answer from the supervisor."""


class WorkerBusy(Exception):
    pass


@lru_cache(maxsize=1)
def _code() -> str:
    return shipped_source("sandbox_mcp.py_worker")


@lru_cache(maxsize=1)
def _helpers_code() -> str:
    return shipped_source("sandbox_mcp.sandbox_helpers")


class Worker:
    def __init__(self, backend: Backend) -> None:
        self.backend = backend

    async def start(
        self, handle: dict, key: str, gen: int, *, max_quiet: float | None = None, ws_mark: str = ""
    ) -> None:
        """Start the supervisor in a sandbox where none is running. The key goes in over standard input only."""
        b = self.backend
        cfg = {
            **b.runner_config(handle),
            "key": key,
            "gen": gen,
            "code": _code(),
            "helpers_code": _helpers_code(),
            "work": b.work_dir(handle),
            "control": b.control_dir(handle),
            "prewarm": PREWARM,
            "grace": GRACE,
        }
        if max_quiet is not None:
            cfg["max_quiet"] = float(max_quiet)
        if ws_mark:
            cfg["ws_mark"] = ws_mark
        told = json.dumps(cfg)
        script = f"exec {shlex.quote(b.python())} -I -c {shlex.quote(_BOOT)} {len(told.encode())} {shlex.quote(b.control_dir(handle))}"
        r = await b.run(handle, script, timeout=60, stdin=told, trusted=True)
        if r.exit_code != 0 or r.stdout.strip() != "ready":
            raise RuntimeError(f"Python did not start: {r.stderr.strip()[-300:]}")

    async def ask(
        self, handle: dict, key: str, gen: int, op: str, *, wait: int = 15, **fields: object
    ) -> dict:
        b = self.backend
        nonce = secrets.token_hex(16)
        raw = bytes.fromhex(key)
        line = messages.seal(raw, "request", {"op": op, "gen": gen, "nonce": nonce, **fields}).decode()
        script = f"exec {shlex.quote(b.python())} -I -S -c {shlex.quote(messages.CLIENT)} {shlex.quote(b.control_dir(handle))} {len(line)}"
        r = await b.run(handle, script, timeout=wait, stdin=line, trusted=True)
        if r.exit_code == messages.EXIT_ENDED:
            raise WorkerEnded(op)
        if op in ("ping", "interrupt", "last") and (
            r.timed_out or r.exit_code not in (0, messages.EXIT_NO_WORKER, messages.EXIT_CUT)
        ):
            raise WorkerUnreachable(f"{op} failed transiently (exit={r.exit_code}, timed_out={r.timed_out})")
        body = messages.unseal(raw, "reply", r.stdout.encode()) if r.exit_code == 0 else None
        if not body or body.get("nonce") != nonce or body.get("gen") != gen:
            if op == "run" and r.exit_code != messages.EXIT_NO_WORKER:
                raise WorkerCut(op)
            raise WorkerGone(op)
        return body

    async def run(self, handle: dict, key: str, gen: int, cell: str, code: str, timeout: int) -> dict:
        got = await self.ask(
            handle, key, gen, "run", wait=timeout + GRACE + 150, cell=cell, code=code, timeout=timeout
        )
        if not got.get("ok"):
            if got.get("busy"):
                raise WorkerBusy(got["busy"])
            if got.get("workspace_lost"):
                raise WorkerWorkspaceLost("run")
            raise WorkerGone("run")
        return got

    async def last(self, handle: dict, key: str, gen: int, *, wait: int = 15) -> dict:
        """The cell that is running or ran last, and its reply once it has one."""
        return await self.ask(handle, key, gen, "last", wait=wait)

    async def interrupt(self, handle: dict, key: str, gen: int, cell: str = "*") -> bool:
        return bool((await self.ask(handle, key, gen, "interrupt", cell=cell)).get("hit"))

    async def ping(self, handle: dict, key: str, gen: int, *, wait: int = 15) -> dict:
        return await self.ask(handle, key, gen, "ping", wait=wait)
