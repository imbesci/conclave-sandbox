from __future__ import annotations

import asyncio
import contextlib
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import Any

from sandbox_mcp.backends.base.limits import MAX_OUTPUT, MAX_STREAM_BYTES


@dataclass
class ExecResult:
    exit_code: int
    stdout: str
    stderr: str
    timed_out: bool = False

    def clipped(self) -> dict:
        def clip(s: str) -> str:
            return (
                s
                if len(s) <= MAX_OUTPUT
                else s[: MAX_OUTPUT // 2] + "\n...[clipped]...\n" + s[-MAX_OUTPUT // 2 :]
            )

        return {
            "exit_code": self.exit_code,
            "stdout": clip(self.stdout),
            "stderr": clip(self.stderr),
            "timed_out": self.timed_out,
        }


class _TooMuch(Exception):
    pass


async def collect(
    proc: asyncio.subprocess.Process, stdin: str | None, timeout: float, kill: Callable[[], None]
) -> tuple[bytes, bytes, str]:
    """``communicate`` with a limit on time and on how much is held. The last part says why it was cut: time, size or ""."""
    held = {proc.stdout: bytearray(), proc.stderr: bytearray()}

    async def feed() -> None:
        if stdin is None:
            return
        with contextlib.suppress(BrokenPipeError, ConnectionResetError):
            proc.stdin.write(stdin.encode())
            await proc.stdin.drain()
        proc.stdin.close()

    async def read(stream: asyncio.StreamReader) -> None:
        while chunk := await stream.read(65_536):
            held[stream] += chunk
            if len(held[stream]) > MAX_STREAM_BYTES:
                raise _TooMuch

    async def everything(*steps: Awaitable[Any], seconds: float) -> None:
        tasks = [asyncio.ensure_future(s) for s in steps]
        try:
            await asyncio.wait_for(asyncio.gather(*tasks), seconds)
        finally:
            for t in tasks:
                t.cancel()
            await asyncio.gather(*tasks, return_exceptions=True)

    async def discard(stream: asyncio.StreamReader) -> None:
        while await stream.read(65_536):
            pass

    async def stopped(reader: Callable[[asyncio.StreamReader], Awaitable[None]]) -> None:
        """Kill it and see it end. asyncio only calls a process ended once its pipes are read empty."""
        kill()
        with contextlib.suppress(_TooMuch, TimeoutError):
            await everything(reader(proc.stdout), reader(proc.stderr), proc.wait(), seconds=5)

    why = ""
    try:
        await everything(feed(), read(proc.stdout), read(proc.stderr), proc.wait(), seconds=timeout)
    except _TooMuch:
        why = "size"
        await stopped(discard)
    except TimeoutError:
        why = "time"
        await stopped(read)
    except asyncio.CancelledError:
        kill()
        raise
    return bytes(held[proc.stdout]), bytes(held[proc.stderr]), why
