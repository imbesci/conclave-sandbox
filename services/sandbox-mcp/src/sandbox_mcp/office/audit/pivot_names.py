from __future__ import annotations

from sandbox_mcp.office.audit.limits import _INTEGRAL_DECIMAL_RE, _MAX_PIVOT_NAME_LEN
from sandbox_mcp.office.audit.streams import _DISALLOWED_EXCEL_AUTO_PREFIXES


class _NameUnion:
    """M-1: Live, read-only union of name sets, so testing one pivot formula never copies 50,000 item names."""

    __slots__ = ("_sets",)

    def __init__(self, *sets: set[str]) -> None:
        self._sets = sets

    def __contains__(self, name: object) -> bool:
        return any(name in s for s in self._sets)


def _add_pivot_name(names: set[str], raw_name: str, *, cap: int, numeric: bool = False) -> None:
    """M-1: Record a PivotTable field/item caption as Excel can write it in a formula: exactly as stored (`'Revenue '`),
    trimmed, and for numeric items without a redundant `.0` (`2024.0` -> `2024`)."""
    stripped = raw_name.strip()
    if not stripped or len(raw_name) > _MAX_PIVOT_NAME_LEN:
        return
    if stripped.lower().startswith(_DISALLOWED_EXCEL_AUTO_PREFIXES):
        return
    variants = [raw_name.lower(), stripped.lower()]
    if numeric and _INTEGRAL_DECIMAL_RE.fullmatch(stripped):
        variants.append(stripped.split(".", 1)[0])
    for variant in variants:
        if len(names) < cap:
            names.add(variant)
