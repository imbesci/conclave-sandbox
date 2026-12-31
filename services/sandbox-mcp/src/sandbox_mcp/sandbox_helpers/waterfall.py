from __future__ import annotations

import re

from sandbox_mcp.sandbox_helpers.chart_style import chart_style, save_fig
from sandbox_mcp.sandbox_helpers.number_text import _fmt_num

_TOTAL_LABEL = re.compile(r"(sub-?total|total|ending)|(net|final|closing|close|end)$", re.IGNORECASE)


_END_LABEL = re.compile(r"(net|final|closing|close|end|exit|pro[ -]?forma)\b", re.IGNORECASE)


_MONTH = (
    r"\b(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sept?(ember)?|oct(ober)?|nov(ember)?|dec(ember)?)"
    r"(?![a-z])"
)


_LEVEL_LABEL = re.compile(
    r"\b(ebit(da)?|profit|income|earnings|revenue|margin|nav|aum|balance|leverage|value|position|adjusted|[ln]tm|ttm|run[ -]?rate)\b"
    r"|\b(19|20)\d\d|\b[fc]ye? ?'?\d|\b[qh][1-4]\b|\b[1-4][qh] ?'?\d|" + _MONTH + r"[ '-]*\d\d",
    re.IGNORECASE,
)


_CHANGE_LABEL = re.compile(
    r"^[+\-−–Δ]|\b(change|growth|increase|decrease|decline|impact|effect|movement)\b", re.IGNORECASE
)


def _decimals(v: float) -> int:
    return next((d for d in range(6) if abs(v - round(v, d)) <= 1e-9 * max(1.0, abs(v))), 6)


def _label_kind(label: str) -> str:
    """What a label is about, without its dates or that it opens: the same for FY23 and FY24E, or Opening debt and Debt."""
    text = re.sub(_MONTH, "month", label.lower())
    return re.sub(r"\d+[aefpb]?\b|\b(opening|starting|start|beginning|initial)\b|[\W\d_]", "", text)


def waterfall_totals(
    labels: list[str], values: list[float], marks: list[bool | None] | None = None
) -> set[int]:
    """Which bars of a waterfall are totals, drawn from zero, when nobody said: the first, which opens it, and any later
    one that comes last and is called a total, or that the bars before it add up to, but for rounding, and whose name fits.

    A last bar named as a level (FY24, NAV), or like the first one, may be 5% off: parts are rounded one by one. With
    another name, only a figure of three digits or more counts: 5, 3 and 8 may well be three changes. Q3 after Q2 is one
    more period and no level. ``marks`` decides for the bars where it has True or False. The web app follows the same
    rules for the bars after the first: `waterfallTotals` in conclave-edge's chart-spec.ts.
    """
    totals: set[int] = set()
    running, places = 0.0, 0
    kinds = [_label_kind(str(label)) for label in labels] + [""] * (len(values) - len(labels))
    for i, value in enumerate(values):
        last = i == len(values) - 1
        label = str(labels[i]).strip() if i < len(labels) else ""
        places = max(places, _decimals(value))
        named, is_end = bool(_TOTAL_LABEL.match(label)), bool(_END_LABEL.match(label))
        no_level = bool(_CHANGE_LABEL.search(label)) or (i > 0 and kinds[i] == kinds[i - 1])
        is_level = not no_level and (
            bool(_LEVEL_LABEL.search(label)) or (last and kinds[i] != "" and kinds[i] == kinds[0])
        )
        rounding = min(0.5 * 10**-places * (i + 1), (0.05 if is_end else 0.005) * abs(value))
        if last and (is_end or is_level):
            rounding = 0.05 * abs(running)
        total = i == 0 or (named and last)
        if not total and i > 1 and value and abs(value - running) <= rounding + 1e-9 * abs(value):
            digits = len(f"{abs(value) * 10**places:.0f}".rstrip("0"))
            total = named or is_end or is_level or (not no_level and digits > 2)
        if marks and i < len(marks) and marks[i] is not None:
            total = bool(marks[i])
        if total:
            totals.add(i)
        running = value if total else running + value
    return totals


def save_waterfall(
    path: str,
    labels: list[str],
    values: list[float],
    *,
    totals: set[int] | list[int] | None = None,
    title: str = "",
    subtitle: str = "",
    ylabel: str = "",
    fmt: str | None = None,
    pct_fraction: bool = True,
    figsize: tuple[float, float] = (9.2, 4.8),
    source: str = "",
) -> str:
    """Render and save an institutional financial bridge / waterfall chart.

    ``totals`` says which bars are totals, drawn from zero, by index: ``[0, -1]`` for an opening and a closing figure,
    ``[]`` when all are changes. Give it whenever you can. Without it, see ``waterfall_totals``.
    """
    import matplotlib.pyplot as plt
    import numpy as np

    chart_style()
    n = len(labels)
    total_idx = (
        {(i + n if i < 0 else i) for i in totals if -n <= i < n}
        if totals is not None
        else waterfall_totals(labels, [float(v) for v in values])
    )
    pos = np.arange(n)

    bottoms: list[float] = []
    heights: list[float] = []
    colors: list[str] = []
    running = 0.0
    for i, raw in enumerate(values):
        v = float(raw)
        if i in total_idx:
            bottoms.append(0.0)
            heights.append(v)
            colors.append("#1B365D")
            running = v
        else:
            bottoms.append(running if v >= 0 else running + v)
            heights.append(abs(v))
            colors.append("#0F766E" if v >= 0 else "#BE123C")
            running += v

    fig, ax = plt.subplots(figsize=figsize)
    bars = ax.bar(pos, heights, bottom=bottoms, width=0.56, color=colors)
    for i, (bar, raw) in enumerate(zip(bars, values, strict=False)):
        v = float(raw)
        is_neg_total = i in total_idx and v < 0
        y_pos = bar.get_y() + bar.get_height()
        prefix = "+" if (i not in total_idx and v > 0) else ""
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            y_pos,
            f"{prefix}{_fmt_num(v, fmt, pct_fraction=pct_fraction)}",
            ha="center",
            va="top" if is_neg_total else "bottom",
            fontsize=8.8,
            fontweight="bold" if i in total_idx else "normal",
            color="#0F172A",
        )
    ax.axhline(0, color="#94A3B8", linewidth=0.8)
    ax.set_xticks(pos)
    ax.set_xticklabels(labels, rotation=18 if n > 6 else 0, ha="right" if n > 6 else "center")
    if ylabel:
        ax.set_ylabel(ylabel)
    if title:
        ax.set_title(title, loc="left", color="#0F172A", pad=18 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color="#64748B")
    return save_fig(fig, path, source=source)
