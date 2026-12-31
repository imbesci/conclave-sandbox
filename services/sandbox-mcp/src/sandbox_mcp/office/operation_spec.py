from __future__ import annotations

from typing import Any


class OpSpec(dict):
    """One operation, which names itself and the field when a required one is missing."""

    def __init__(self, index: int, spec: Any) -> None:
        if not isinstance(spec, dict):
            raise ValueError(f"operation {index} must be an object with an `op`, not {type(spec).__name__}")
        super().__init__(spec)
        self.index = index

    def __missing__(self, key: str) -> Any:
        given = ", ".join(sorted(str(k) for k in self if k != "op"))[:200] or "none"
        raise ValueError(
            f"operation {self.index} ({self.get('op')}) is missing `{key}`; fields given: {given}"
        )
