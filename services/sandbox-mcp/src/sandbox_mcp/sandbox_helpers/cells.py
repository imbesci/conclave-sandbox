from __future__ import annotations

import json
import math
import re
from collections.abc import Iterable
from datetime import date, datetime, time
from decimal import Decimal
from typing import Any

from sandbox_mcp.sandbox_helpers.dynamic_arrays import _uses_dynamic_array_func
from sandbox_mcp.sandbox_helpers.formula_checks import _formula_is_unsafe
from sandbox_mcp.sandbox_helpers.formula_names import _normalize_xlfn_formula
from sandbox_mcp.sandbox_helpers.formula_rules import _ILLEGAL_XL_CTRL_RE, _ROW_TMPL_RE
from sandbox_mcp.sandbox_helpers.palette import EXCEL_FORMATS


def _clean_sheet_name(name: str) -> str:
    cleaned = _ILLEGAL_XL_CTRL_RE.sub("", str(name))
    return re.sub(r"[:\\/?*\[\]]", " ", cleaned).strip()[:31] or "Sheet"


def _unique_sheet_name(name: str, existing: Iterable[str]) -> str:
    """Clean and deduplicate an Excel worksheet title while strictly preserving the 31-character Excel limit (M-5)."""
    base = _clean_sheet_name(name)
    taken = {str(s).lower() for s in existing}
    if base.lower() not in taken:
        return base
    n = 2
    while True:
        suffix = f" ({n})"
        cand = f"{base[: 31 - len(suffix)].rstrip()}{suffix}"
        if cand.lower() not in taken:
            return cand
        n += 1


def _dedupe_columns(cols: list[Any]) -> list[str]:
    used: set[str] = set()
    out: list[str] = []
    for raw in cols:
        base = str(raw).strip()
        cand = base
        n = 2
        while cand in used:
            cand = f"{base}_{n}"
            n += 1
        used.add(cand)
        out.append(cand)
    return out


def _render_row_formula(tmpl: str, cur_r: int) -> str:
    return _ROW_TMPL_RE.sub(lambda m: str(cur_r + int(m.group(1) or 0)), tmpl)


class Formula:
    """Explicit wrapper marking a string as an intentional Excel formula for ``ExcelReport``."""

    def __init__(self, expr: str) -> None:
        raw = str(expr).strip()
        if not raw.startswith("="):
            raw = "=" + raw
        if _formula_is_unsafe(raw):
            raise ValueError(f"Unsafe Excel formula blocked: {raw[:80]}")
        self.expr = _normalize_xlfn_formula(raw)


def _safe_cell_value(val: Any, *, allow_formula: bool = False) -> Any:
    """Normalize scalars/NA/tz-aware datetimes and keep non-formula values safe for openpyxl cells."""
    if isinstance(val, Formula):
        return val.expr
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    tname = type(val).__name__
    tmod = type(val).__module__.split(".")[0]
    if tname in ("NAType", "NaTType") or (tmod in ("pandas", "numpy") and str(val) in ("<NA>", "NaT")):
        return None
    if isinstance(val, Decimal):
        return val if val.is_finite() else None
    if isinstance(val, (int, float)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return None
        return val
    if tname == "datetime64" and tmod == "numpy":
        s_val = str(val)
        if s_val == "NaT":
            return None
        try:
            import pandas as pd

            return pd.Timestamp(val).to_pydatetime().replace(tzinfo=None)
        except Exception:
            return datetime.fromisoformat(s_val[:26])
    if tname == "timedelta64" and tmod == "numpy":
        s_val = str(val)
        if s_val == "NaT":
            return None
        try:
            import pandas as pd

            return str(pd.Timedelta(val))
        except Exception:
            return s_val
    if tname == "Period" and tmod == "pandas":
        return _ILLEGAL_XL_CTRL_RE.sub("", str(val))
    if hasattr(val, "tzinfo") and getattr(val, "tzinfo", None) is not None:
        to_py = getattr(val, "to_pydatetime", None)
        dt = to_py() if callable(to_py) else val
        return dt.replace(tzinfo=None)
    if isinstance(val, (datetime, date, time)):
        return val
    item_fn = getattr(val, "item", None)
    if callable(item_fn) and tmod in ("numpy", "pandas"):
        try:
            return _safe_cell_value(item_fn(), allow_formula=allow_formula)
        except Exception:
            return _ILLEGAL_XL_CTRL_RE.sub("", str(val))
    if isinstance(val, str):
        clean_str = _ILLEGAL_XL_CTRL_RE.sub("", val)
        if allow_formula and clean_str.startswith("="):
            if _formula_is_unsafe(clean_str):
                raise ValueError(f"Unsafe Excel formula blocked: {clean_str[:80]}")
            return _normalize_xlfn_formula(clean_str)
        return clean_str
    if isinstance(val, (list, tuple, set, frozenset, dict)):
        try:
            raw_json = json.dumps(list(val) if isinstance(val, (set, frozenset)) else val, default=str)
        except (TypeError, ValueError):
            raw_json = str(val)
        return _ILLEGAL_XL_CTRL_RE.sub("", raw_json)
    return _ILLEGAL_XL_CTRL_RE.sub("", str(val))


def _assign_cell(
    ws: Any,
    row: int,
    column: int,
    val: Any,
    *,
    allow_formula: bool = False,
    da_cells: set[tuple[Any, str]] | None = None,
) -> Any:
    """Write a cell safely: non-formula strings starting with '=' stay plain text with ``quotePrefix=True``
    (never evaluated by Excel, no visible literal apostrophe), while dynamic-array formulas (`FILTER`/`SORT`/
    `ANCHORARRAY`/etc.) are written as `ArrayFormula` and tracked for `xl/metadata.xml` (`cm="1"`, M-3)."""
    safe = _safe_cell_value(val, allow_formula=allow_formula)
    if allow_formula and isinstance(safe, str) and _uses_dynamic_array_func(safe):
        from openpyxl.worksheet.formula import ArrayFormula

        cell = ws.cell(row=row, column=column)
        cell.value = ArrayFormula(cell.coordinate, safe)
        if da_cells is not None:
            da_cells.add((ws, cell.coordinate))
        return cell
    cell = ws.cell(row=row, column=column, value=safe)
    if isinstance(safe, str) and not allow_formula and safe.startswith("="):
        cell.data_type = "s"
        cell.quotePrefix = True
    return cell


def _excel_fmt(spec: str | None) -> str | None:
    if not spec:
        return None
    return EXCEL_FORMATS.get(spec, spec)


def _is_numeric(val: Any) -> bool:
    if isinstance(val, bool) or val is None:
        return False
    if isinstance(val, Decimal):
        return val.is_finite()
    if isinstance(val, (int, float)):
        return not (isinstance(val, float) and (math.isnan(val) or math.isinf(val)))
    item_fn = getattr(val, "item", None)
    if callable(item_fn) and type(val).__module__.split(".")[0] in ("numpy", "pandas"):
        try:
            inner = item_fn()
            return isinstance(inner, (int, float)) and not isinstance(inner, bool)
        except Exception:
            return False
    return False
