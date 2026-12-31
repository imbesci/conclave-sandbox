from __future__ import annotations

import io
import math
import os
import re
from typing import Any

from sandbox_mcp.pptx_builder.chart_fonts import _register_brand_fonts
from sandbox_mcp.pptx_builder.number_format import _chart_number, _fmt_val
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale
from sandbox_mcp.pptx_builder.themes import DeckTheme
from sandbox_mcp.pptx_templates.colors import relative_luminance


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


def _draw_stacked_totals(
    labels,
    prefix,
    suffix,
    cs,
    fg_c,
    muted_c,
    grid_c,
    ax,
    series_clean: list[tuple[str, list[float | None], str]],
    x_idx,
) -> None:
    tops, lows = [0.0] * len(labels), [0.0] * len(labels)
    for sname, given, clr in series_clean:
        vals = [v or 0.0 for v in given]
        starts = [t if v >= 0 else low for t, low, v in zip(tops, lows, vals)]
        at = [i for i in x_idx if given[i] is not None]
        ax.bar(
            at,
            [vals[i] for i in at],
            width=0.56,
            bottom=[starts[i] for i in at],
            label=sname,
            color=clr,
            zorder=3,
        )
        tops = [t + max(v, 0.0) for t, v in zip(tops, vals)]
        lows = [low + min(v, 0.0) for low, v in zip(lows, vals)]
    if min(lows) < 0:
        ax.axhline(0, color=muted_c, linewidth=0.9 * cs, zorder=4)
    for i, (top, low) in enumerate(zip(tops, lows)):
        if all(vs[i] is None for _, vs, _ in series_clean):
            continue
        tot = top + low
        ax.text(
            i,
            top + (max(tops or [1]) * 0.02),
            _fmt_val(tot, prefix, suffix),
            ha="center",
            va="bottom",
            fontsize=8.5 * cs,
            fontweight="bold",
            color=fg_c,
        )
    ax.set_xticks(x_idx)
    ax.set_xticklabels(
        [lbl[:16] for lbl in labels],
        fontsize=9 * cs,
        color=fg_c,
        rotation=18 if len(labels) > 6 else 0,
    )
    ax.grid(axis="y", linestyle="--", linewidth=0.7 * cs, color=grid_c, zorder=0)
    ax.set_xlim(-0.6, len(labels) - 0.4)
    ax.set_ylim(min(lows or [0.0]) * 1.18, (max(tops or [1.0]) or -min(lows) * 0.15 or 1.0) * 1.18)


def _draw_lines(
    ctype,
    labels,
    prefix,
    suffix,
    cs,
    fg_c,
    grid_c,
    ax,
    series_clean: list[tuple[str, list[float | None], str]],
    every,
    x_idx,
) -> None:
    if ctype in ("line", "area"):
        for sname, given, clr in series_clean:
            vals = [math.nan if v is None else v for v in given]
            ax.plot(
                x_idx,
                vals,
                marker="o",
                linewidth=2.4 * cs,
                markersize=5.5 * cs,
                label=sname,
                color=clr,
                zorder=4,
            )
            if ctype == "area":
                ax.fill_between(x_idx, vals, alpha=0.14, color=clr, zorder=2)
            if len(series_clean) <= 2 and len(labels) <= 8:
                for i, v in enumerate(given):
                    if v is None:
                        continue
                    ax.text(
                        i,
                        v,
                        f" {_fmt_val(v, prefix, suffix)}",
                        ha="center",
                        va="bottom",
                        fontsize=8 * cs,
                        fontweight="bold",
                        color=fg_c,
                    )
        ax.set_xticks(x_idx)
        ax.set_xticklabels([lbl[:15] for lbl in labels], fontsize=9 * cs, color=fg_c)
        ax.grid(axis="y", linestyle="--", linewidth=0.7 * cs, color=grid_c, zorder=0)
    else:
        n_s = len(series_clean)
        bar_w = 0.66 / max(1, n_s)
        max_v, min_v = max(every), min(every)
        span = max(1.0, max_v - min(0.0, min_v))
        for si, (sname, vals, clr) in enumerate(series_clean):
            given = [(i + (si - (n_s - 1) / 2) * bar_w, v) for i, v in enumerate(vals) if v is not None]
            ax.bar(
                [o for o, _ in given],
                [v for _, v in given],
                width=bar_w * 0.9,
                label=sname,
                color=clr,
                zorder=3,
            )
            if len(labels) * n_s <= 14:
                for o, v in given:
                    y_pos = v + span * 0.02 if v >= 0 else v - span * 0.04
                    ax.text(
                        o,
                        y_pos,
                        _fmt_val(v, prefix, suffix),
                        ha="center",
                        va="bottom" if v >= 0 else "top",
                        fontsize=8 * cs,
                        fontweight="bold",
                        color=fg_c,
                    )
        ax.set_xticks(x_idx)
        ax.set_xticklabels(
            [lbl[:16] for lbl in labels],
            fontsize=9 * cs,
            color=fg_c,
            rotation=18 if len(labels) > 6 else 0,
        )
        ax.grid(axis="y", linestyle="--", linewidth=0.7 * cs, color=grid_c, zorder=0)
        ax.set_xlim(-0.6, len(labels) - 0.4)
        ax.set_ylim(
            min(0.0, min_v * 1.18),
            max_v * 1.18 if max_v > 0 else (1.0 if min_v >= 0 else span * 0.06),
        )


def _style_axes(
    cs, fg_c, muted_c, grid_c, ax, series_clean: list[tuple[str, list[float | None], str]]
) -> None:
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax.spines[spine].set_color(grid_c)
        ax.spines[spine].set_linewidth(0.8 * cs)
    ax.tick_params(colors=muted_c, labelsize=8.5 * cs, length=0)
    if len(series_clean) > 1:
        ax.legend(
            loc="lower left",
            bbox_to_anchor=(-0.01, 1.02),
            ncol=min(4, len(series_clean)),
            frameon=False,
            fontsize=9 * cs,
            labelcolor=fg_c,
            borderaxespad=0.0,
        )


def _save_figure(
    theme: DeckTheme,
    ctype,
    ctitle,
    cs,
    bg_c,
    fig,
    ax,
    series_clean: list[tuple[str, list[float | None], str]],
) -> bytes | None:
    if ctitle:
        if ctype in ("donut", "pie"):
            fig.suptitle(
                ctitle,
                x=0.04,
                y=0.96,
                ha="left",
                fontsize=11.5 * cs,
                fontweight="bold",
                color=f"#{theme.title}",
            )
        else:
            ax.set_title(
                ctitle,
                fontsize=11.5 * cs,
                fontweight="bold",
                color=f"#{theme.title}",
                loc="left",
                pad=(30 if len(series_clean) > 1 else 12) * cs,
            )

    if ctitle and ctype in ("donut", "pie"):
        fig.tight_layout(pad=0.6, rect=[0.0, 0.0, 1.0, 0.90])
    else:
        fig.tight_layout(pad=0.6)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=220, facecolor=bg_c, metadata={"Software": ""})
    return buf.getvalue()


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


def _draw_chart(
    chart: dict[str, Any],
    theme: DeckTheme,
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
    series_clean: list[tuple[str, list[float | None], str]],
    every,
) -> None:
    from sandbox_mcp.sandbox_helpers.waterfall import waterfall_totals

    x_idx = list(range(len(labels)))
    if ctype in ("horizontal_bar", "hbar"):
        n_s = len(series_clean)
        bar_h = 0.66 / max(1, n_s)
        lo, hi = min(0.0, *every), max(0.0, *every)
        span = (hi - lo) or 1.0
        for si, (sname, vals, clr) in enumerate(series_clean):
            given = [(i + (si - (n_s - 1) / 2) * bar_h, v) for i, v in enumerate(vals) if v is not None]
            ax.barh(
                [o for o, _ in given],
                [v for _, v in given],
                height=bar_h * 0.9,
                label=sname,
                color=clr,
                zorder=3,
            )
            for o, v in given:
                ax.text(
                    v + span * (0.015 if v >= 0 else -0.015),
                    o,
                    _fmt_val(v, prefix, suffix),
                    va="center",
                    ha="left" if v >= 0 else "right",
                    fontsize=8.5 * cs,
                    fontweight="bold",
                    color=fg_c,
                )
        ax.set_yticks(x_idx)
        ax.set_yticklabels([lbl[:26] for lbl in labels], fontsize=9 * cs, color=fg_c)
        ax.grid(axis="x", linestyle="--", linewidth=0.7 * cs, color=grid_c, zorder=0)
        ax.set_ylim(len(labels) - 0.5, -0.5)
        ax.set_xlim(lo - span * 0.22 if lo < 0 else 0, hi + span * 0.22 if hi > 0 or lo == 0 else 0)
        if lo < 0:
            ax.axvline(0, color=muted_c, linewidth=0.9 * cs, zorder=4)
        ax.xaxis.set_visible(False)
    elif ctype == "stacked_bar":
        _draw_stacked_totals(labels, prefix, suffix, cs, fg_c, muted_c, grid_c, ax, series_clean, x_idx)
    elif ctype == "waterfall":
        _, steps, _ = series_clean[0]
        vals = [v or 0.0 for v in steps]
        n_v = len(vals)
        given = chart.get("totals")
        if isinstance(given, list):
            totals = {i + n_v if i < 0 else i for i in given if isinstance(i, int) and -n_v <= i < n_v}
        else:
            totals = waterfall_totals(labels, vals, marks)
        running = 0.0
        for i, v in enumerate(vals):
            if steps[i] is None:
                continue
            if i in totals:
                bot, h = 0.0, v
                clr = palette[0] if i == 0 else f"#{theme.table_hdr_bg}"
                running = v
            else:
                bot = running if v >= 0 else running + v
                h = abs(v)
                clr = f"#{theme.positive}" if v >= 0 else f"#{theme.negative}"
                running += v
            ax.bar(i, h, bottom=bot, width=0.56, color=clr, zorder=3)
            top_y = bot + h
            lbl_s = ("+" if v > 0 and i not in totals else "") + _fmt_val(v, prefix, suffix)
            ax.text(
                i,
                top_y + (max(abs(x) for x in vals) or 1.0) * 0.02,
                lbl_s,
                ha="center",
                va="bottom",
                fontsize=8.5 * cs,
                fontweight="bold",
                color=fg_c,
            )
        ax.set_xticks(x_idx)
        ax.set_xticklabels([lbl[:15] for lbl in labels], fontsize=9 * cs, color=fg_c)
        ax.set_xlim(-0.6, len(labels) - 0.4)
        ax.grid(axis="y", linestyle="--", linewidth=0.7 * cs, color=grid_c, zorder=0)
    else:
        _draw_lines(ctype, labels, prefix, suffix, cs, fg_c, grid_c, ax, series_clean, every, x_idx)

    _style_axes(cs, fg_c, muted_c, grid_c, ax, series_clean)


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
