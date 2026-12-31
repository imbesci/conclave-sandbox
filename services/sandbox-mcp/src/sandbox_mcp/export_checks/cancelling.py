from __future__ import annotations

import asyncio
import contextlib
import contextvars
import os
import threading
import time
from collections.abc import Callable
from typing import Any


def _check_server_abort(deadline: float | None, cancel_event: threading.Event | None) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise TimeoutError("export audit cancelled")
    if deadline is not None and time.monotonic() >= deadline:
        raise TimeoutError("export audit timed out")


_FRESH_THREAD_SLOTS = threading.BoundedSemaphore(min(32, (os.cpu_count() or 1) + 4))


async def _run_in_fresh_thread[T](fn: Callable[..., T], /, *args: Any, **kwargs: Any) -> T:
    """H-1: Run `fn` in its own short-lived daemon thread instead of a pooled `asyncio.to_thread` worker.

    libxml2 interns every tag, attribute, PI target, and short whitespace run in a per-thread `xmlDict` that is only
    freed when the OS thread exits, so a pooled worker grows with every hostile file it ever parsed. Uses an
    `asyncio.Event` signalled via `loop.call_soon_threadsafe` (zero busy-polling) and releases the bounded concurrency
    slot before waking the event loop so the awaiting coroutine resumes immediately without blocking on OS thread join."""
    loop = asyncio.get_running_loop()
    done = asyncio.Event()
    ctx = contextvars.copy_context()
    outcome: list[Any] = [None, None]

    def _worker() -> None:
        try:
            with _FRESH_THREAD_SLOTS:
                outcome[0] = ctx.run(fn, *args, **kwargs)
        except BaseException as exc:
            outcome[1] = exc
        finally:
            with contextlib.suppress(RuntimeError):
                loop.call_soon_threadsafe(done.set)

    thread = threading.Thread(target=_worker, name="sandbox-audit", daemon=True)
    thread.start()
    await done.wait()
    result, error = outcome
    outcome[0] = outcome[1] = None
    if error is not None:
        if isinstance(error, StopIteration):
            raise RuntimeError("worker raised StopIteration") from error
        raise error
    return result
