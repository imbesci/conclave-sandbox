from __future__ import annotations

import re
from typing import Any

from sandbox_mcp.office.formulas.tokens import _UNQUOTED_IDENT_RE


def _format_sheet_prefix(name: str) -> str:
    needs_quote = bool(re.search(r"[^A-Za-z0-9_]", name)) or bool(re.match(r"^[0-9]", name))
    escaped = name.replace("'", "''")
    return f"'{escaped}'!" if needs_quote else f"{name}!"


def _rewrite_sheet_refs_in_formula(formula: str, rename_map: dict[str, str]) -> str:
    """Simultaneously rewrite cross-sheet references (`OldName!` or `'Old Name'!`) outside double-quoted
    string literals so string constants are NEVER corrupted and swapped names never collide (M4, N4, N10)."""
    if not formula or not rename_map:
        return formula
    lookup = {k.lower(): _format_sheet_prefix(v) for k, v in rename_map.items()}
    out: list[str] = []
    i = 0
    n = len(formula)
    while i < n:
        ch = formula[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(formula[i : j + 1])
            i = j + 1
            continue
        if ch == "'":
            j = i + 1
            while j < n:
                if formula[j] == "'":
                    if j + 1 < n and formula[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            if j < n and formula[j] == "'" and j + 1 < n and formula[j + 1] == "!":
                raw_name = formula[i + 1 : j].replace("''", "'")
                repl = lookup.get(raw_name.lower())
                out.append(repl if repl is not None else formula[i : j + 2])
                i = j + 2
                continue
            out.append(formula[i : j + 1])
            i = j + 1
            continue
        m = _UNQUOTED_IDENT_RE.match(formula[i:])
        if m:
            ident = m.group(0)
            end = i + len(ident)
            if end < n and formula[end] == "!":
                repl = lookup.get(ident.lower())
                out.append(repl if repl is not None else formula[i : end + 1])
                i = end + 1
                continue
            out.append(ident)
            i = end
            continue
        out.append(ch)
        i += 1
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


_FORMULA_CELL_REF_RE = re.compile(r"(\$?[A-Za-z]{1,3})(\$?)(\d+)")


_QUALIFIED_REF_RE = re.compile(r"!\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?")


def _shift_formula_row_refs(formula: str, old_row: int, new_row: int) -> str:
    """Shift unanchored same-sheet row references matching `old_row` to `new_row`, preserving quotes and cross-sheet refs."""
    if old_row == new_row or not formula:
        return formula
    out: list[str] = []
    n = len(formula)
    i = 0
    while i < n:
        ch = formula[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            out.append(formula[i:j])
            i = j
            continue
        if ch == "'":
            j = i + 1
            while j < n:
                if formula[j] == "'":
                    if j + 1 < n and formula[j + 1] == "'":
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            out.append(formula[i:j])
            i = j
            continue
        if ch == "!":
            qm = _QUALIFIED_REF_RE.match(formula, i)
            if qm:
                out.append(qm.group(0))
                i = qm.end()
                continue
        m = _FORMULA_CELL_REF_RE.match(formula, i)
        if m:
            prev_ch = formula[i - 1] if i > 0 else ""
            next_ch = formula[m.end()] if m.end() < n else ""
            if (
                prev_ch not in ("!", "_", ".")
                and not prev_ch.isalnum()
                and next_ch not in ("_", "(", "!", ".")
                and not next_ch.isalnum()
            ):
                col_part, row_abs, row_str = m.group(1), m.group(2), m.group(3)
                if not row_abs and int(row_str) == old_row:
                    out.append(f"{col_part}{new_row}")
                    i = m.end()
                    continue
        out.append(ch)
        i += 1
    return "".join(out)
