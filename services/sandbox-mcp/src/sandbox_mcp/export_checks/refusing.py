from __future__ import annotations

from collections.abc import Callable, Iterator
from contextlib import contextmanager


class ExportRefused(Exception):
    """The file may not leave the sandbox. The message says why, in words for the user."""


@contextmanager
def refusing_on(*errors: type[Exception], message: str) -> Iterator[None]:
    """Turn these errors into a refusal. `{}` in the message is what the error says."""
    try:
        yield
    except errors as exc:
        raise ExportRefused(message.format(exc)) from exc


def refusal_of[**P](check: Callable[P, object], *args: P.args, **kwargs: P.kwargs) -> str | None:
    """Why the check refuses, or None if it passes."""
    try:
        check(*args, **kwargs)
    except ExportRefused as exc:
        return str(exc)
    return None
