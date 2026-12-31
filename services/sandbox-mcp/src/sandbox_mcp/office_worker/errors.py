from __future__ import annotations

MAX_ERROR_CHARS = 300


def _safe_error_message(exc: Exception) -> str:
    """What went wrong, on one short line and without a traceback (M1). The caller labels it like any other output, so it
    may quote the caller's own file and operations."""
    msg = " ".join(str(exc).split())
    if not (isinstance(exc, ValueError) and msg):
        msg = f"{type(exc).__name__}: {msg}" if msg else type(exc).__name__
    return msg if len(msg) <= MAX_ERROR_CHARS else f"{msg[: MAX_ERROR_CHARS - 1]}…"


def _died(exit_code: int | None, stderr: str) -> str:
    last = next((line.strip() for line in reversed(stderr.splitlines()) if line.strip()), "no error output")
    return f"office processor exceeded resource limits or terminated unexpectedly (exit code {exit_code}: {last[:MAX_ERROR_CHARS]})"
