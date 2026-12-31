from __future__ import annotations

import re
from typing import Any

from sandbox_mcp.office.formulas.quoted import quote_end
from sandbox_mcp.office.formulas.tokens import _UNQUOTED_IDENT_RE

_FORMULA_CELL_REF_RE = re.compile(r"(\$?[A-Za-z]{1,3})(\$?)(\d+)")
_QUALIFIED_REF_RE = re.compile(r"!\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?")


def _format_sheet_prefix(name: str) -> str:
    needs_quote = bool(re.search(r"[^A-Za-z0-9_]", name)) or bool(re.match(r"^[0-9]", name))
    escaped = name.replace("'", "''")
    return f"'{escaped}'!" if needs_quote else f"{name}!"


def _rewrite_sheet_refs_in_formula(formula: str, rename_map: dict[str, str]) -> str:
    """Simultaneously rewrite cross-sheet references (`OldName!` or `'Old Name'!`) outside double-quoted
    string literals so string constants are NEVER corrupted and swapped names never collide (M4, N4, N10)."""
    if not formula or not rename_map:
        return formula
    new_prefixes = {old.lower(): _format_sheet_prefix(new) for old, new in rename_map.items()}
    out: list[str] = []
    at = 0
    while at < len(formula):
        char = formula[at]
        word = _UNQUOTED_IDENT_RE.match(formula[at:])
        name = None
        if char in "\"'":
            closed_at = quote_end(formula, at)
            end = closed_at or len(formula)
            if char == "'" and closed_at:
                name = formula[at + 1 : end - 1].replace("''", "'")
        elif word:
            end = at + word.end()
            name = word.group(0)
        else:
            end = at + 1
        if name is not None and formula[end : end + 1] == "!":
            end += 1
            out.append(new_prefixes.get(name.lower(), formula[at:end]))
        else:
            out.append(formula[at:end])
        at = end
    return "".join(out)


def _parse_col_1based(spec: Any) -> int:
    """Parse an Excel column specification (1-based int or column letter like 'B', 'AA') into a 1-based index."""
    if isinstance(spec, bool) or spec is None:
        raise ValueError("column must be a 1-based integer or Excel column letter")
    if isinstance(spec, int):
        if 1 <= spec <= 16384:
            return spec
        raise ValueError(f"column index out of range: {spec}")
    raw = str(spec).strip().upper()
    if raw.isdigit():
        val = int(raw)
        if 1 <= val <= 16384:
            return val
        raise ValueError(f"column index out of range: {spec}")
    if not re.fullmatch(r"[A-Z]{1,3}", raw):
        raise ValueError(f"invalid Excel column reference: {spec!r}")
    idx = 0
    for ch in raw:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    if not (1 <= idx <= 16384):
        raise ValueError(f"column index out of range: {spec}")
    return idx


def _moved_cell_ref(formula: str, match: re.Match[str], old_row: int, new_row: int) -> str | None:
    """The cell reference at `match` on its new row, or None if it is not a plain reference to the old row."""
    before = formula[match.start() - 1] if match.start() > 0 else ""
    after = formula[match.end() : match.end() + 1]
    if before in ("!", "_", ".") or before.isalnum() or after in ("_", "(", "!", ".") or after.isalnum():
        return None
    column, dollar, row = match.groups()
    return None if dollar or int(row) != old_row else f"{column}{new_row}"


def _shift_formula_row_refs(formula: str, old_row: int, new_row: int) -> str:
    """Shift unanchored same-sheet row references matching `old_row` to `new_row`, preserving quotes and cross-sheet refs."""
    if old_row == new_row or not formula:
        return formula
    out: list[str] = []
    at = 0
    while at < len(formula):
        other_sheet = _QUALIFIED_REF_RE.match(formula, at)
        cell = _FORMULA_CELL_REF_RE.match(formula, at)
        moved = _moved_cell_ref(formula, cell, old_row, new_row) if cell else None
        if formula[at] in "\"'":
            end = quote_end(formula, at) or len(formula)
        elif other_sheet:
            end = other_sheet.end()
        elif cell and moved:
            end = cell.end()
        else:
            end = at + 1
        out.append(moved or formula[at:end])
        at = end
    return "".join(out)
