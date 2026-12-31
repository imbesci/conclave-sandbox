from __future__ import annotations

import types


def _describe_names(space: dict, built_in: set[str]) -> list[str]:
    """Names this session has made, newest last, with just enough about each to use it again."""
    out = []
    for name, value in list(space.items()):
        if name.startswith("_") or name in built_in or isinstance(value, types.ModuleType):
            continue
        kind = type(value).__name__
        size = ""
        try:
            shape = (
                getattr(value, "shape", None)
                if type(value).__module__.split(".")[0] in ("pandas", "numpy")
                else None
            )
            if isinstance(shape, tuple):
                size = " " + "x".join(str(int(n)) for n in shape)
            elif type(value) in (list, dict, set, tuple, str):
                size = f" of {len(value)}"
        except Exception:
            pass
        out.append(f"{name} ({kind}{size})")
    return out[-40:]
