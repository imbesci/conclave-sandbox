from __future__ import annotations

import math
import re
from decimal import Decimal
from typing import Any


def shown_decimals(values: list[float], least: int, *, computed: int = 4) -> int:
    """How many decimals show these numbers together without losing digits people act on (0.085, 1.0825)."""
    need, whole = least, 1
    for v in values:
        if not math.isfinite(v):
            continue
        text = f"{v:.6g}"
        if float(text) != float(f"{v:.12g}"):
            text = f"{v:.{computed}g}"
        need = max(need, -int(Decimal(text).as_tuple().exponent))
        whole = max(whole, len(str(int(abs(v)))))
    return max(least, min(need, 9 - whole))


def _fmt_val(v: float, prefix: str = "", suffix: str = "") -> str:
    sign = "-" if v < 0 else ""
    av = abs(v)
    if abs(av - round(av)) < 1e-6:
        num = f"{round(av):,}"
    elif av >= 100:
        num = f"{av:,.1f}"
    else:
        num = f"{av:,.{shown_decimals([av], 2)}f}".rstrip("0").rstrip(".")
    return f"{sign}{prefix}{num}{suffix}"


_CHART_NUMBER_RE = re.compile(r"(\()?\s*([-−+]?)\s*[$€£¥]?\s*([-−]?)((?:\d[\d,]*)?(?:\.\d+)?)\s*%?\s*(\))?")


def _chart_number(v: Any) -> float | None:
    """A chart's value. None for one that is missing or can't be read: it is left out, never drawn as zero."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, str):
        m = _CHART_NUMBER_RE.fullmatch(v.strip())
        if not m or not m[4] or bool(m[1]) != bool(m[5]):
            return None
        n = float(m[4].replace(",", ""))
        return -n if m[1] or "-" in m[2] + m[3] or "−" in m[2] + m[3] else n
    try:
        n = float(v)
    except (TypeError, ValueError):
        return None
    return n if math.isfinite(n) else None
