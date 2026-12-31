from __future__ import annotations

import math
from pathlib import Path

import pytest
from sandbox_mcp.sandbox_helpers import column_meaning, excel_report, waterfall


def _drawn_bars(monkeypatch: pytest.MonkeyPatch, draw) -> list[tuple[float, float]]:
    """Where each bar that ``draw`` makes starts, and how tall it is."""
    from matplotlib.axes import Axes

    bars: list[tuple[float, float]] = []
    real = Axes.bar

    def spy(self, *args, **kwargs):
        made = real(self, *args, **kwargs)
        bars.extend((round(float(b.get_y()), 6), round(float(b.get_height()), 6)) for b in made)
        return made

    monkeypatch.setattr(Axes, "bar", spy)
    draw()
    return bars


WATERFALLS = [
    (["FY23 EBITDA", "Price", "Volume", "FX"], [100, 12, 5, -8], [(0, 100), (100, 12), (112, 5), (109, 8)]),
    (["Price", "Volume", "Net new debt"], [12, 5, 3], [(0, 12), (12, 5), (17, 3)]),
    (["Price", "Volume", "Mix"], [5, 3, 8], [(0, 5), (5, 3), (8, 8)]),
    (
        ["Opening", "Debt", "Growth", "Closing"],
        [3.5, 0.9, -0.3, 4.1],
        [(0, 3.5), (3.5, 0.9), (4.1, 0.3), (0, 4.1)],
    ),
    (
        ["FY23", "Price", "FX", "FY24"],
        [100.2, 12.3, -3.1, 109.5],
        [(0, 100.2), (100.2, 12.3), (109.4, 3.1), (0, 109.5)],
    ),
    (["Start", "Other", "Total"], [10, 5, 18], [(0, 10), (10, 5), (0, 18)]),
    (
        ["Revenue", "Costs", "Gross profit", "Overheads"],
        [100, -60, 40, -25],
        [(0, 100), (40, 60), (0, 40), (15, 25)],
    ),
]


@pytest.mark.parametrize(("labels", "values", "bars"), WATERFALLS)
def test_waterfalls_draw_only_real_totals_from_zero(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    labels: list[str],
    values: list[float],
    bars: list[tuple[float, float]],
) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    chart = {"type": "waterfall", "labels": labels, "series": [{"name": "v", "values": values}]}
    theme = resolve_theme("institutional")
    with monkeypatch.context() as m:
        assert (
            _drawn_bars(m, lambda: waterfall.save_waterfall(str(tmp_path / "w.png"), labels, values)) == bars
        )
    with monkeypatch.context() as m:
        assert _drawn_bars(m, lambda: _render_chart_png(chart, 5_000_000, 3_000_000, theme)) == bars


def test_waterfall_totals_that_are_given_are_kept(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    labels, values, theme = ["Start", "Step", "Result"], [10, 5, 14], resolve_theme("institutional")
    rows = [{"stage": lbl, "val": v} for lbl, v in zip(labels, values, strict=True)]
    rows[-1]["isTotal"] = True
    for draw in (
        lambda: waterfall.save_waterfall(str(tmp_path / "w.png"), labels, values, totals=[0, -1]),
        lambda: _render_chart_png(
            {"type": "waterfall", "labels": labels, "values": values, "totals": [0, -1]},
            5_000_000,
            3_000_000,
            theme,
        ),
        lambda: _render_chart_png(
            {"type": "waterfall", "xKey": "stage", "data": rows}, 5_000_000, 3_000_000, theme
        ),
    ):
        with monkeypatch.context() as m:
            assert _drawn_bars(m, draw) == [(0, 10), (10, 5), (0, 14)]


def test_a_stacked_deck_chart_keeps_negative_parts_below_zero(monkeypatch: pytest.MonkeyPatch) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    series = [{"name": n, "values": [v]} for n, v in (("Core", 100), ("NewCo", -30), ("Other", 20))]
    chart = {"type": "stacked_bar", "labels": ["2026"], "series": series}
    bars = _drawn_bars(
        monkeypatch, lambda: _render_chart_png(chart, 5_000_000, 3_000_000, resolve_theme("institutional"))
    )
    assert bars == [(0, 100), (0, -30), (100, 20)]


@pytest.mark.parametrize(
    ("labels", "values", "totals"),
    [
        (["FY23", "Price", "FX", "FY24"], [100, 12, -3, 110], {0, 3}),
        (["FY23 EBITDA", "Price", "Volume", "FX", "FY24 EBITDA"], [100, 12, 5, -8, 110], {0, 4}),
        (["FY23", "Price", "FX", "FY24"], [1000, 120, -30, 1095], {0, 3}),
        (["Start", "Price", "FX", "LTM"], [100, 12, -3, 110], {0, 3}),
        (["2024A", "Price", "FX", "2025E"], [100, 12, -3, 110], {0, 3}),
        (["Q4 23", "Price", "FX", "Q4 24"], [100, 12, -3, 110], {0, 3}),
        (["Dec-23", "Q1", "Q2", "Dec-24"], [100, 12, -3, 110], {0, 3}),
        (["Start", "Price", "FX", "EBIT"], [100, 12, -3, 110], {0, 3}),
        (["Start", "Inflows", "Fees", "NAV"], [100, 12, -3, 110], {0, 3}),
        (["Opening debt", "Drawn", "Repaid", "Debt"], [100, 12, -3, 110], {0, 3}),
        (["期初", "价格", "数量", "期末"], [100, 12, -3.5, 108.5], {0, 3}),
        (["Price", "Volume", "Mix", "FX"], [12, 5, -3, -8], {0}),
        (["Price", "Volume", "Mix"], [5, 3, 8], {0}),
        (["FY23", "Price", "Volume", "FX"], [100, 12, -3, 110], {0}),
        (["Start", "Price", "FX", "EBITDA growth"], [100, 12, -3, 110], {0}),
        (["FY23", "Price", "FX", "FY24"], [100, 12, -3, 130], {0}),
        (["Q1", "Q2", "Q3"], [10, 5, 15], {0}),
        (["2022", "2023", "2024E"], [125, 110, 235], {0}),
    ],
)
def test_a_waterfalls_closing_level_may_be_off_the_sum_by_rounding(
    labels: list[str], values: list[float], totals: set[int]
) -> None:
    assert waterfall.waterfall_totals(labels, values) == totals


def _chart_drawing(draw, monkeypatch: pytest.MonkeyPatch, method: str) -> list[list[float]]:
    """What was given to ``Axes.bar``, ``barh`` or ``plot`` as values, call by call."""
    from matplotlib.axes import Axes

    calls: list[list[float]] = []
    real = getattr(Axes, method)

    def spy(self, at, values, *args, **kwargs):
        calls.append(list(values))
        return real(self, at, values, *args, **kwargs)

    with monkeypatch.context() as m:
        m.setattr(Axes, method, spy)
        assert draw()
    return calls


@pytest.mark.parametrize(
    ("kind", "method"), [("bar", "bar"), ("stacked_bar", "bar"), ("horizontal_bar", "barh")]
)
def test_a_deck_chart_leaves_out_missing_values(
    monkeypatch: pytest.MonkeyPatch, kind: str, method: str
) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    values = [4, None, 0, "n/a", "(1,200)", float("nan")]
    chart = {"type": kind, "labels": list("abcdef"), "series": [{"name": "v", "values": values}]}
    drawn = _chart_drawing(
        lambda: _render_chart_png(chart, 5_000_000, 3_000_000, resolve_theme("institutional")),
        monkeypatch,
        method,
    )
    assert drawn == [[4, 0, -1200]]


def test_a_deck_line_has_a_gap_and_a_waterfall_no_bar_for_a_missing_value(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    theme = resolve_theme("institutional")
    line = {"type": "line", "xKey": "y", "data": [{"y": "a"}, {"y": "b", "v": 2}, {"y": "c", "v": 3}]}
    [[first, *rest]] = _chart_drawing(
        lambda: _render_chart_png(line, 5_000_000, 3_000_000, theme), monkeypatch, "plot"
    )
    assert math.isnan(first) and rest == [2, 3]
    steps = {
        "type": "waterfall",
        "labels": ["Start", "Price", "FX"],
        "series": [{"name": "v", "values": [10, None, -4]}],
    }
    assert _drawn_bars(monkeypatch, lambda: _render_chart_png(steps, 5_000_000, 3_000_000, theme)) == [
        (0, 10),
        (6, 4),
    ]


def test_a_chart_without_any_value_is_not_drawn() -> None:
    from sandbox_mcp.pptx_builder.charts import _render_chart_png
    from sandbox_mcp.pptx_builder.theme_choice import resolve_theme

    chart = {"type": "bar", "labels": ["a", "b"], "series": [{"name": "v", "values": [None, "n/a"]}]}
    assert _render_chart_png(chart, 5_000_000, 3_000_000, resolve_theme("institutional")) is None


@pytest.mark.parametrize(
    ("header", "values", "adds"),
    [
        ("Year", [2024, 2025], False),
        ("Vintage year", [2019, 2021], False),
        ("Rank", [1, 2], False),
        ("Leverage", [4.1, 5.2], False),
        ("EV/EBITDA", [11.0, 9.5], False),
        ("Share price", [102.5, 88.0], False),
        ("Year 1", [100, 120], True),
        ("FY2024", [2010.0, 1990.0], True),
        ("Revenue", [10, 20], True),
        ("Gross margin", [1200.0, 900.0], True),
        ("% of total", [0.4, 0.6], True),
        ("Units", [2000, 1950], True),
        ("Amount due", [2000, 1950], True),
        ("Due", [2027, 2030], False),
        ("BP", [40.0, 60.0], True),
        ("BP plc", [40.0, 60.0], True),
        ("Spread (bp)", [450, 500], False),
        ("Change bps", [25, 50], False),
    ],
)
def test_only_columns_that_add_up_are_totalled(header: str, values: list[float], adds: bool) -> None:
    assert column_meaning.adds_up(header, values) is adds


def test_the_total_row_leaves_out_years_unless_asked(tmp_path: Path) -> None:
    rows = [{"Fund": "A", "Year": 2023, "Commitment": 10.0}, {"Fund": "B", "Year": 2024, "Commitment": 20.0}]
    rep = excel_report.ExcelReport("Funds")
    ws = rep.add_sheet("S")
    hdr, end = rep.add_table(ws, rows, total_row=True)
    assert ws.cell(row=end, column=2).value is None
    assert ws.cell(row=end, column=3).value == f"=SUM(C{hdr + 1}:C{end - 1})"
