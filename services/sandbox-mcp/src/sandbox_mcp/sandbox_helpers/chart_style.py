from __future__ import annotations

import os
from typing import Any


def chart_style() -> None:
    """Apply clean institutional matplotlib styling (no top/right spines, crisp light grid, readable typography)."""
    import matplotlib as mpl

    mpl.rcParams.update(
        {
            "figure.facecolor": "#FFFFFF",
            "axes.facecolor": "#FFFFFF",
            "axes.edgecolor": "#CBD5E1",
            "axes.linewidth": 0.8,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "axes.grid": True,
            "axes.grid.axis": "y",
            "grid.color": "#E2E8F0",
            "grid.linewidth": 0.7,
            "grid.linestyle": "-",
            "axes.axisbelow": True,
            "axes.titlesize": 13,
            "axes.titleweight": "bold",
            "axes.titlepad": 12,
            "axes.labelsize": 10,
            "axes.labelcolor": "#334155",
            "xtick.color": "#475569",
            "ytick.color": "#475569",
            "xtick.labelsize": 9.5,
            "ytick.labelsize": 9.5,
            "legend.frameon": False,
            "legend.fontsize": 9.5,
            "font.sans-serif": ["DejaVu Sans", "Arial", "Helvetica"],
            "figure.dpi": 160,
            "text.parse_math": False,
        }
    )


def save_fig(fig: Any, path: str, *, source: str = "", dpi: int = 160) -> str:
    """Apply tight layout, optional source footer, save PNG, and close the figure cleanly."""
    import matplotlib.pyplot as plt

    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    if source:
        fig.text(0.01, 0.01, f"Source: {source}", fontsize=8, color="#64748B", style="italic")
        fig.tight_layout(rect=(0, 0.04, 1, 1))
    else:
        fig.tight_layout()
    fig.savefig(path, dpi=dpi, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    return path
