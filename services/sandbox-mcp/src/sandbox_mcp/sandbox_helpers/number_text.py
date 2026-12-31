from __future__ import annotations


def _fmt_currency(val: float, decimals: int, suffix: str = "") -> str:
    sign = "-" if val < 0 else ""
    return f"{sign}${abs(val):,.{decimals}f}{suffix}"


def _fmt_num(val: float, fmt: str | None, *, pct_fraction: bool = True) -> str:
    """Format a chart label value. ``fmt='%'`` / ``'%0'`` always treat inputs as fractions (matching Excel ``0.0%``);
    use ``fmt='%pts'`` / ``'%pts0'`` or ``pct_fraction=False`` for already-multiplied percentage points."""
    if fmt is None:
        if abs(val) >= 1000:
            return f"{val:,.0f}"
        if abs(val) >= 10:
            return f"{val:,.1f}"
        return f"{val:,.2f}"
    if fmt == "$M":
        return _fmt_currency(val, 1, "M")
    if fmt == "$K":
        return _fmt_currency(val, 1, "K")
    if fmt == "$B":
        return _fmt_currency(val, 2, "B")
    if fmt in ("$", "$0"):
        return _fmt_currency(val, 0)
    if fmt == "$2":
        return _fmt_currency(val, 2)
    if fmt == "%":
        return f"{val * 100:.1f}%" if pct_fraction else f"{val:.1f}%"
    if fmt == "%0":
        return f"{val * 100:.0f}%" if pct_fraction else f"{val:.0f}%"
    if fmt == "%2":
        return f"{val * 100:.2f}%" if pct_fraction else f"{val:.2f}%"
    if fmt == "%pts":
        return f"{val:.1f}%"
    if fmt == "%pts0":
        return f"{val:.0f}%"
    if fmt == "x":
        return f"{val:.1f}x"
    if fmt == "x2":
        return f"{val:.2f}x"
    if fmt == "bps":
        return f"{val:,.0f} bps"
    if fmt == "int":
        return f"{val:,.0f}"
    if fmt == "dec":
        return f"{val:,.2f}"
    if fmt == "dec1":
        return f"{val:,.1f}"
    try:
        return format(val, fmt)
    except Exception:
        return f"{val:,.1f}"
