from __future__ import annotations

import httpx


class SessionBusy(Exception):
    """The session is busy or sandbox capacity is full; caller should show this plain message."""


class _WarmSandboxDead(Exception):
    """A warm-pool sandbox died or ended before being claimed; retry with a clean sandbox."""


def _refused_for_good(exc: Exception) -> bool:
    """Whether core looked at an event and will never take it, however often it is sent: it is malformed, or its task is gone.

    Anything else can come right by itself. A 400 or 404 may well be from a proxy, or from a core too old to know the route."""
    if not isinstance(exc, httpx.HTTPStatusError):
        return False
    if exc.response.status_code == 422:
        return True
    if exc.response.status_code != 404:
        return False
    try:
        said = exc.response.json()
    except ValueError:
        return False
    return isinstance(said, dict) and said.get("detail") == "unknown task"
