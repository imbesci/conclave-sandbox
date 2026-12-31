from __future__ import annotations

import os
from typing import Any, NamedTuple

from sandbox_mcp.pptx_builder.chart_data import _clean_series, _read_chart_data
from sandbox_mcp.pptx_builder.chart_drawing import _draw_chart, _save_figure
from sandbox_mcp.pptx_builder.chart_fonts import _register_brand_fonts
from sandbox_mcp.pptx_builder.number_format import _fmt_val
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _is_tinted
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _draw_pie(ctype, prefix, suffix, cs, bg_c, fg_c, palette, ax, pos_pairs):
    p_labels, p_vals = zip(*pos_pairs)
    total = sum(p_vals) or 1.0
    colors = [palette[i % len(palette)] for i in range(len(p_vals))]
    wedge_props = {"width": 0.42 if ctype == "donut" else 1.0, "edgecolor": bg_c, "linewidth": 2.2}
    wedges, _ = ax.pie(
        p_vals,
        colors=colors,
        startangle=90,
        counterclock=False,
        wedgeprops=wedge_props,
    )
    legend_labels = [
        f"{lbl}  ({_fmt_val(v, prefix, suffix)} · {v / total * 100:.1f}%)" for lbl, v in zip(p_labels, p_vals)
    ]
    ax.legend(
        wedges,
        legend_labels,
        loc="center left",
        bbox_to_anchor=(0.98, 0.5),
        frameon=False,
        fontsize=9.5 * cs,
        labelcolor=fg_c,
    )
    return total


def _write_donut_total(theme: DeckTheme, ctype, prefix, suffix, cs, muted_c, ax, total) -> None:
    if ctype == "donut":
        ax.text(
            0,
            0.06,
            _fmt_val(total, prefix, suffix),
            ha="center",
            va="center",
            fontsize=15 * cs,
            fontweight="bold",
            color=f"#{theme.title}",
        )
        ax.text(0, -0.14, "Total", ha="center", va="center", fontsize=8.5 * cs, color=muted_c)


class _ChartData(NamedTuple):
    marks: Any
    kind: str
    labels: list[str]
    series: list[Any]
    prefix: str
    suffix: str
    title: str


def _draw_chart_image(
    chart: dict[str, Any],
    theme: DeckTheme,
    custom_fonts: list[tuple[str, bytes]] | None,
    data: _ChartData,
    size_in: tuple[float, float],
) -> bytes | None:
    import matplotlib.font_manager as fm
    import matplotlib.pyplot as plt

    cs = max(1.0, min(1.5, _canvas_scale(theme)))
    chart_bg_hex = theme.surface if _is_tinted(theme) else theme.bg
    bg_c = f"#{chart_bg_hex}"
    fg_c = f"#{theme.text}"
    muted_c = f"#{theme.muted}"
    grid_c = f"#{theme.border}"
    palette = [f"#{c}" for c in theme.chart_palette]

    font_chain = _register_brand_fonts(custom_fonts, fm)

    for f_cand in (theme.body_font, theme.heading_font, "DejaVu Sans", "Arial", "Helvetica"):
        if f_cand and f_cand not in font_chain:
            font_chain.append(f_cand)

    fig, ax = plt.subplots(figsize=size_in, dpi=220)
    try:
        series_clean = _clean_series(data.labels, data.series, bg_c, palette, font_chain, fig, ax)

        every = [v for _, vs, _ in series_clean for v in vs if v is not None]
        if not every:
            return None

        if data.kind in ("donut", "pie"):
            _, vals, _ = series_clean[0]
            pos_pairs = [(lbl, max(0.0, v)) for lbl, v in zip(data.labels, vals) if v is not None and v > 0]
            if not pos_pairs:
                return None
            total = _draw_pie(data.kind, data.prefix, data.suffix, cs, bg_c, fg_c, palette, ax, pos_pairs)
            _write_donut_total(theme, data.kind, data.prefix, data.suffix, cs, muted_c, ax, total)
            ax.set_aspect("equal")
        else:
            _draw_chart(
                chart,
                theme,
                data.marks,
                data.kind,
                data.labels,
                data.prefix,
                data.suffix,
                cs,
                fg_c,
                muted_c,
                grid_c,
                palette,
                ax,
                series_clean,
                every,
            )

        return _save_figure(theme, data.kind, data.title, cs, bg_c, fig, ax, series_clean)
    except Exception:
        return None
    finally:
        plt.close(fig)


def _render_chart_png(
    chart: dict[str, Any],
    width_emu: int,
    height_emu: int,
    theme: DeckTheme,
    *,
    custom_fonts: list[tuple[str, bytes]] | None = None,
) -> bytes | None:
    """Render a crisp 220-DPI deterministic matplotlib PNG matched to the active corporate palette & fonts."""
    try:
        os.environ.setdefault("MPLCONFIGDIR", "/tmp/conclave-mpl")
        import matplotlib

        matplotlib.use("Agg")
    except Exception:
        return None

    marks, ctype, labels, raw_series = _read_chart_data(chart)

    if not labels or not raw_series:
        return None

    prefix = str(chart.get("value_prefix") or chart.get("valuePrefix") or "")
    suffix = str(chart.get("value_suffix") or chart.get("valueSuffix") or "")
    ctitle = str(chart.get("title") or "").strip()

    w_in = max(3.6, width_emu / 914_400.0)
    h_in = max(2.2, height_emu / 914_400.0)
    data = _ChartData(marks, ctype, labels, raw_series, prefix, suffix, ctitle)
    return _draw_chart_image(chart, theme, custom_fonts, data, (w_in, h_in))
