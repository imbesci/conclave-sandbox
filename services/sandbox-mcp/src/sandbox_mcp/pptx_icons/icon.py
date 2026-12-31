from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class IconDef:
    name: str
    category: str
    strokes: tuple[str, ...]
    fills: tuple[str, ...] = ()


def _ic(name: str, category: str, *strokes: str, fills: tuple[str, ...] = ()) -> tuple[str, IconDef]:
    return name, IconDef(name=name, category=category, strokes=strokes, fills=fills)
