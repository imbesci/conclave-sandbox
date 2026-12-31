from __future__ import annotations

import os
from typing import Any

from sandbox_mcp.pptx_builder.chart_data import _clean_series, _read_chart_data
from sandbox_mcp.pptx_builder.chart_drawing import _draw_chart, _save_figure
from sandbox_mcp.pptx_builder.chart_fonts import _register_brand_fonts
from sandbox_mcp.pptx_builder.number_format import _fmt_val
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import relative_luminance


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
        import matplotlib.font_manager as fm
        import matplotlib.pyplot as plt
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
    cs = max(1.0, min(1.5, _canvas_scale(theme)))
    bg_is_tinted = (not theme.is_dark) and (relative_luminance(theme.bg) < 0.86)
    chart_bg_hex = theme.surface if bg_is_tinted else theme.bg
    bg_c = f"#{chart_bg_hex}"
    fg_c = f"#{theme.text}"
    muted_c = f"#{theme.muted}"
    grid_c = f"#{theme.border}"
    palette = [f"#{c}" for c in theme.chart_palette]

    font_chain = _register_brand_fonts(custom_fonts, fm)

    for f_cand in (theme.body_font, theme.heading_font, "DejaVu Sans", "Arial", "Helvetica"):
        if f_cand and f_cand not in font_chain:
            font_chain.append(f_cand)

    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=220)
    try:
        series_clean = _clean_series(labels, raw_series, bg_c, palette, font_chain, fig, ax)

        every = [v for _, vs, _ in series_clean for v in vs if v is not None]
        if not every:
            return None

        if ctype in ("donut", "pie"):
            _, vals, _ = series_clean[0]
            pos_pairs = [(lbl, max(0.0, v)) for lbl, v in zip(labels, vals) if v is not None and v > 0]
            if not pos_pairs:
                return None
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
                f"{lbl}  ({_fmt_val(v, prefix, suffix)} · {v / total * 100:.1f}%)"
                for lbl, v in zip(p_labels, p_vals)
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
            ax.set_aspect("equal")
        else:
            _draw_chart(
                chart,
                theme,
                marks,
                ctype,
                labels,
                prefix,
                suffix,
                cs,
                fg_c,
                muted_c,
                grid_c,
                palette,
                ax,
                series_clean,
                every,
            )

        return _save_figure(theme, ctype, ctitle, cs, bg_c, fig, ax, series_clean)
    except Exception:
        return None
    finally:
        plt.close(fig)
