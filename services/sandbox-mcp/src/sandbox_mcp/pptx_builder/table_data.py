from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from sandbox_mcp.pptx_builder.measures import _NUMERIC_CELL_RE

_TOTAL_WORDS = ("total", "subtotal", "portfolio total", "grand total", "net total")


@dataclass(frozen=True)
class TableData:
    columns: list[str]
    rows: list[list[str]]
    has_total: bool
    numeric: list[bool]


def _column_names(table: dict[str, Any]) -> list[Any]:
    return table.get("columns") or table.get("headers") or table.get("header") or table.get("cols") or []


def _column_count(table: dict[str, Any]) -> int:
    first_row = (table.get("rows") or [None])[0]
    if _column_names(table):
        return len(_column_names(table))
    return len(first_row) if isinstance(first_row, (dict, list, tuple)) else 1


def _read_table(table: dict[str, Any]) -> TableData:
    """Every row with as many cells as there are columns, all of them text."""
    raw_rows = list(table.get("rows") or [])
    columns = [str(name) for name in _column_names(table)]
    if raw_rows and isinstance(raw_rows[0], dict):
        columns = columns or [str(name) for name in raw_rows[0]]
        raw_rows = [[r.get(c, "") if isinstance(r, dict) else "" for c in columns] for r in raw_rows]
    if not columns and raw_rows:
        columns = [f"Col {i + 1}" for i in range(len(raw_rows[0]))]
    count = max(1, len(columns))
    rows = [
        [str(v) if v is not None else "" for v in (list(row) + [""] * max(0, count - len(row)))[:count]]
        for row in raw_rows
    ]
    has_total = bool(table.get("total_row")) or bool(
        rows and rows[-1][0].strip().lower().startswith(_TOTAL_WORDS)
    )
    return TableData(columns, rows, has_total, [_is_numeric_column(rows, i) for i in range(count)])


def _is_numeric_column(rows: list[list[str]], index: int) -> bool:
    filled = [row[index].strip() for row in rows if row[index].strip() not in ("", "-", "—", "N/A")]
    if not filled:
        return False
    numbers = sum(1 for value in filled if _NUMERIC_CELL_RE.match(value))
    return numbers >= max(1, int(len(filled) * 0.7))
