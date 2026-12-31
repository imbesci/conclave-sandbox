from __future__ import annotations

import re
from typing import Any

from sandbox_mcp.pptx_builder.number_format import _chart_number


def _read_chart_data(chart: dict[str, Any]):
    marks: list[bool | None] = []
    ctype = str(chart.get("type") or "bar").strip().lower().replace("-", "_")
    labels = [str(x) for x in (chart.get("labels") or chart.get("categories") or [])]
    raw_series = list(chart.get("series") or [])
    if not raw_series and chart.get("values"):
        raw_series = [{"name": str(chart.get("series_name") or "Value"), "values": chart["values"]}]
    if not raw_series and isinstance(chart.get("data"), list) and chart["data"]:
        rows = chart["data"]
        x_key = str(chart.get("xKey") or chart.get("x_key") or "")
        if not x_key and isinstance(rows[0], dict):
            x_key = next((k for k, v in rows[0].items() if isinstance(v, str)), "")
        if x_key:
            labels = [str(r.get(x_key, "")) for r in rows if isinstance(r, dict)]
            marks = [
                None if m is None else bool(m)
                for m in (r.get("isTotal", r.get("is_total")) for r in rows if isinstance(r, dict))
            ]
            dict_rows = [r for r in rows if isinstance(r, dict)]
            num_keys = [
                k
                for k in dict.fromkeys(k for r in dict_rows for k in r)
                if k != x_key
                and k not in ("isTotal", "is_total")
                and any(
                    isinstance(r.get(k), (int, float)) and not isinstance(r.get(k), bool) for r in dict_rows
                )
            ]
            raw_series = [{"name": k, "values": [r.get(k) for r in dict_rows]} for k in num_keys]
    return marks, ctype, labels, raw_series


def _clean_series(
    labels, raw_series, bg_c, palette, font_chain, fig, ax
) -> list[tuple[str, list[float | None], str]]:
    import matplotlib.pyplot as plt

    fig.patch.set_facecolor(bg_c)
    ax.set_facecolor(bg_c)
    plt.rcParams["font.sans-serif"] = font_chain

    series_clean: list[tuple[str, list[float | None], str]] = []
    for idx, s in enumerate(raw_series):
        if not isinstance(s, dict):
            continue
        vals = [_chart_number(v) for v in (s.get("values") or [])[: len(labels)]]
        vals += [None] * (len(labels) - len(vals))
        clr = str(s.get("color") or "").lstrip("#")
        color_hex = f"#{clr}" if re.fullmatch(r"[0-9A-Fa-f]{6}", clr) else palette[idx % len(palette)]
        series_clean.append((str(s.get("name") or f"Series {idx + 1}"), vals, color_hex))
    return series_clean
