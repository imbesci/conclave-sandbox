from __future__ import annotations

from typing import Any

from sandbox_mcp.sandbox_helpers.chart_style import chart_style, save_fig
from sandbox_mcp.sandbox_helpers.number_text import _fmt_num
from sandbox_mcp.sandbox_helpers.palette import PALETTE


def _normalize_series(series: Any) -> list[tuple[str, list[float]]]:
    if isinstance(series, dict):
        return [(str(k), [float(v) for v in vals]) for k, vals in series.items()]
    return [("Value", [float(v) for v in series])]


def save_bar(
    path: str,
    labels: list[Any],
    series: Any,
    *,
    title: str = "",
    subtitle: str = "",
    ylabel: str = "",
    fmt: str | None = None,
    pct_fraction: bool = True,
    stacked: bool = False,
    horizontal: bool = False,
    show_values: bool = True,
    figsize: tuple[float, float] = (9.0, 4.8),
    source: str = "",
) -> str:
    """Render and save a clean single, grouped, stacked, or horizontal bar chart."""
    import matplotlib.pyplot as plt
    import numpy as np

    chart_style()
    pairs = _normalize_series(series)
    x_labels = [str(x) for x in labels]
    n = len(x_labels)
    pos = np.arange(n)

    fig, ax = plt.subplots(figsize=figsize)
    if horizontal:
        ax.grid(axis="x")
        ax.grid(axis="y", visible=False)
    k = len(pairs)
    width = 0.62 if (stacked or k == 1) else min(0.78 / k, 0.34)
    bottom_pos = np.zeros(n)
    bottom_neg = np.zeros(n)

    for idx, (name, vals) in enumerate(pairs):
        arr = np.array(vals, dtype=float)
        color = PALETTE[idx % len(PALETTE)]
        if stacked:
            base = np.where(arr >= 0, bottom_pos, bottom_neg)
            bars = (
                ax.barh(pos, arr, height=width, left=base, label=name, color=color)
                if horizontal
                else ax.bar(pos, arr, width=width, bottom=base, label=name, color=color)
            )
            bottom_pos = np.where(arr >= 0, bottom_pos + arr, bottom_pos)
            bottom_neg = np.where(arr < 0, bottom_neg + arr, bottom_neg)
        else:
            offset = (idx - (k - 1) / 2.0) * width
            bars = (
                ax.barh(pos + offset, arr, height=width * 0.92, label=name, color=color)
                if horizontal
                else ax.bar(pos + offset, arr, width=width * 0.92, label=name, color=color)
            )
        if show_values and not stacked and k <= 3 and n <= 12:
            for bar, v in zip(bars, arr, strict=False):
                lbl = _fmt_num(float(v), fmt, pct_fraction=pct_fraction)
                if horizontal:
                    ax.text(
                        bar.get_width(),
                        bar.get_y() + bar.get_height() / 2,
                        f" {lbl}",
                        va="center",
                        ha="left" if v >= 0 else "right",
                        fontsize=8.5,
                        color="#334155",
                    )
                else:
                    ax.text(
                        bar.get_x() + bar.get_width() / 2,
                        bar.get_height(),
                        lbl,
                        va="bottom" if v >= 0 else "top",
                        ha="center",
                        fontsize=8.5,
                        color="#334155",
                    )

    if horizontal:
        ax.set_yticks(pos)
        ax.set_yticklabels(x_labels)
        if ylabel:
            ax.set_xlabel(ylabel)
    else:
        ax.set_xticks(pos)
        ax.set_xticklabels(x_labels, rotation=20 if n > 7 else 0, ha="right" if n > 7 else "center")
        if ylabel:
            ax.set_ylabel(ylabel)
    if title:
        ax.set_title(title, loc="left", color="#0F172A", pad=18 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color="#64748B")
    if k > 1:
        ax.legend(loc="upper right", ncol=min(k, 4))
    return save_fig(fig, path, source=source)


def save_line(
    path: str,
    labels: list[Any],
    series: Any,
    *,
    title: str = "",
    subtitle: str = "",
    ylabel: str = "",
    fmt: str | None = None,
    pct_fraction: bool = True,
    area: bool = False,
    figsize: tuple[float, float] = (9.0, 4.8),
    source: str = "",
) -> str:
    """Render and save a clean multi-series line or area chart."""
    import matplotlib.pyplot as plt

    chart_style()
    pairs = _normalize_series(series)
    x_labels = [str(x) for x in labels]
    xs = list(range(len(x_labels)))

    fig, ax = plt.subplots(figsize=figsize)
    for idx, (name, vals) in enumerate(pairs):
        color = PALETTE[idx % len(PALETTE)]
        ax.plot(
            xs,
            vals,
            marker="o" if len(xs) <= 18 else None,
            linewidth=2.2,
            markersize=4.5,
            label=name,
            color=color,
        )
        if area:
            ax.fill_between(xs, vals, alpha=0.12, color=color)
        if vals and len(pairs) <= 4:
            ax.annotate(
                _fmt_num(vals[-1], fmt, pct_fraction=pct_fraction),
                (xs[-1], vals[-1]),
                textcoords="offset points",
                xytext=(6, 0),
                va="center",
                fontsize=8.5,
                fontweight="bold",
                color=color,
            )

    step = max(1, len(x_labels) // 10)
    ax.set_xticks(xs[::step])
    ax.set_xticklabels(
        x_labels[::step],
        rotation=20 if len(x_labels) > 8 else 0,
        ha="right" if len(x_labels) > 8 else "center",
    )
    if ylabel:
        ax.set_ylabel(ylabel)
    if title:
        ax.set_title(title, loc="left", color="#0F172A", pad=18 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color="#64748B")
    if len(pairs) > 1:
        ax.legend(loc="upper left", ncol=min(len(pairs), 4))
    return save_fig(fig, path, source=source)
