from __future__ import annotations

from collections.abc import Callable
from typing import Any, NamedTuple

from sandbox_mcp.sandbox_helpers.cells import (
    Formula,
    _assign_cell,
    _excel_fmt,
    _is_numeric,
    _render_row_formula,
)
from sandbox_mcp.sandbox_helpers.column_meaning import _is_ratio_format, adds_up
from sandbox_mcp.sandbox_helpers.formula_rules import _CELL_COL_TMPL_RE, _ROW_TMPL_RE
from sandbox_mcp.sandbox_helpers.tables import _tabularize


class _TableOptions(NamedTuple):
    formats: dict[str | int, str] | None
    formulas: dict[str | int, str] | None
    total_row: bool | list[str | int]
    total_formulas: dict[str | int, str] | None
    total_label: str
    zebra: bool


class ReportTables:
    def _write_total_cells(
        self,
        start_col: int,
        total_label: str,
        ws,
        st,
        cols,
        number_format_of: Callable[[int, str], str | None],
        tot_r,
        planned_total_expr: dict[int, str],
    ) -> None:
        for j, col_name in enumerate(cols):
            col_idx = start_col + j
            cell = ws.cell(row=tot_r, column=col_idx)
            cell.font = st["total_font"]
            cell.fill = st["total_fill"]
            cell.border = st["total_border"]
            if j == 0:
                cell = _assign_cell(ws, tot_r, col_idx, total_label)
                cell.font = st["total_font"]
                cell.fill = st["total_fill"]
                cell.border = st["total_border"]
                cell.alignment = st["align_left"]
            else:
                if j in planned_total_expr:
                    cell = _assign_cell(
                        ws,
                        tot_r,
                        col_idx,
                        planned_total_expr[j],
                        allow_formula=True,
                        da_cells=self._da_cells,
                    )
                    cell.font = st["total_font"]
                    cell.fill = st["total_fill"]
                    cell.border = st["total_border"]
                cell.alignment = st["align_right"]
                nf = _excel_fmt(number_format_of(j, col_name))
                if nf:
                    cell.number_format = nf

    def _add_total_row(
        self,
        start_col: int,
        total_row: bool | list[str | int],
        total_formulas: dict[str | int, str] | None,
        total_label: str,
        ws,
        st,
        cols,
        fmt_map,
        formula_map,
        data_start,
        numeric_cols: set[int],
        col_numbers: dict[int, list[float]],
        _lookup,
        last_row,
    ):
        from openpyxl.utils import get_column_letter

        tot_r = last_row + 1
        ws.row_dimensions[tot_r].height = 21
        explicit_sum = set(total_row) if isinstance(total_row, (list, tuple, set)) else None
        tot_formula_map = total_formulas or {}

        planned_total_expr: dict[int, str] = {}
        totalled_letters: set[str] = set()
        for j, col_name in enumerate(cols):
            if j == 0:
                continue
            col_let = get_column_letter(start_col + j)
            fmt_spec = _lookup(fmt_map, j, col_name)
            tmpl = _lookup(formula_map, j, col_name)
            tot_override = _lookup(tot_formula_map, j, col_name)
            is_ratio = _is_ratio_format(fmt_spec)
            if tot_override is not None:
                expr = (
                    _render_row_formula(tmpl, tot_r)
                    if (tot_override == "row" and tmpl)
                    else _render_row_formula(tot_override, tot_r)
                )
                planned_total_expr[j] = Formula(expr).expr
                totalled_letters.add(col_let)
            elif explicit_sum is not None:
                if col_name in explicit_sum or j in explicit_sum:
                    planned_total_expr[j] = f"=SUM({col_let}{data_start}:{col_let}{last_row})"
                    totalled_letters.add(col_let)
            elif (
                (j in numeric_cols)
                and not is_ratio
                and adds_up(col_name, col_numbers.get(j, []), money="$" in (fmt_spec or ""))
            ):
                planned_total_expr[j] = f"=SUM({col_let}{data_start}:{col_let}{last_row})"
                totalled_letters.add(col_let)

        if explicit_sum is None:
            for _ in range(len(cols)):
                progressed = False
                for j, col_name in enumerate(cols):
                    if j == 0 or j in planned_total_expr:
                        continue
                    fmt_spec = _lookup(fmt_map, j, col_name)
                    tmpl = _lookup(formula_map, j, col_name)
                    if not tmpl or not _is_ratio_format(fmt_spec):
                        continue
                    if any(m.group(1) for m in _ROW_TMPL_RE.finditer(tmpl)) or "!" in tmpl:
                        continue
                    ref_cols = {m.group(1).upper() for m in _CELL_COL_TMPL_RE.finditer(tmpl)}
                    if ref_cols and not (ref_cols <= totalled_letters):
                        continue
                    planned_total_expr[j] = Formula(_render_row_formula(tmpl, tot_r)).expr
                    totalled_letters.add(get_column_letter(start_col + j))
                    progressed = True
                if not progressed:
                    break

        self._write_total_cells(
            start_col,
            total_label,
            ws,
            st,
            cols,
            lambda j, col_name: _lookup(fmt_map, j, col_name),
            tot_r,
            planned_total_expr,
        )
        return tot_r

    def _write_table_body(
        self, ws, st, start_col: int, header_row: int, cols, rows, options: _TableOptions
    ) -> tuple[int, int]:
        fmt_map = options.formats or {}
        formula_map = options.formulas or {}

        def _lookup(mapping: dict[str | int, str], j: int, col_name: str) -> str | None:
            if col_name in mapping:
                return mapping[col_name]
            if j in mapping:
                return mapping[j]
            return None

        data_start = header_row + 1
        numeric_cols: set[int] = set()
        col_numbers: dict[int, list[float]] = {}

        for i, row_vals in enumerate(rows):
            cur_r = data_start + i
            ws.row_dimensions[cur_r].height = 19
            is_zebra = options.zebra and (i % 2 == 1)
            for j, col_name in enumerate(cols):
                tmpl = _lookup(formula_map, j, col_name)
                if tmpl is not None:
                    expr = _render_row_formula(tmpl, cur_r)
                    raw_val: Any = Formula(expr)
                    is_num = True
                else:
                    raw_val = row_vals[j] if j < len(row_vals) else None
                    is_num = _is_numeric(raw_val)
                    if is_num:
                        col_numbers.setdefault(j, []).append(float(raw_val))
                if is_num:
                    numeric_cols.add(j)
                cell = _assign_cell(
                    ws,
                    cur_r,
                    start_col + j,
                    raw_val,
                    allow_formula=isinstance(raw_val, Formula),
                    da_cells=self._da_cells,
                )
                cell.font = st["body_font"]
                cell.border = st["body_border"]
                cell.alignment = st["align_right"] if is_num else st["align_left"]
                if is_zebra:
                    cell.fill = st["zebra_fill"]
                nf = _excel_fmt(_lookup(fmt_map, j, col_name))
                if nf:
                    cell.number_format = nf

        last_row = data_start + len(rows) - 1 if rows else header_row

        if options.total_row and rows:
            last_row = self._add_total_row(
                start_col,
                options.total_row,
                options.total_formulas,
                options.total_label,
                ws,
                st,
                cols,
                fmt_map,
                formula_map,
                data_start,
                numeric_cols,
                col_numbers,
                _lookup,
                last_row,
            )

        self._cursors[ws.title] = max(self._cursors.get(ws.title, 1), last_row + 2)
        return header_row, last_row

    def add_table(
        self,
        sheet: Any,
        data: Any,
        *,
        headers: list[str] | None = None,
        title: str | None = None,
        start_row: int | None = None,
        start_col: int = 1,
        formats: dict[str | int, str] | None = None,
        formulas: dict[str | int, str] | None = None,
        total_row: bool | list[str | int] = False,
        total_formulas: dict[str | int, str] | None = None,
        total_label: str = "Total",
        zebra: bool = True,
        freeze_header: bool = False,
    ) -> tuple[int, int]:
        """Write a styled table with number formats, optional row formulas (``{r}`` / ``{r-1}`` template), and live ``=SUM`` totals.

        Formula columns default to ``=SUM(...)`` on the Total row (preventing ``SUM(qty)*SUM(price)`` errors); ratio
        formats (``%``, ``x``, ``bps``) or columns opted in via ``total_formulas`` reuse the row formula or a custom formula.
        ``total_row=True`` leaves out columns that don't add up, such as Year or a multiple; name the columns to choose yourself.
        Returns ``(header_row, last_row)`` so subsequent formulas or notes can reference exact Excel row numbers.
        """

        ws = self._ws(sheet)
        st = self._styles()
        cols, rows = _tabularize(data, headers)
        r = start_row if start_row is not None else self._cursors.get(ws.title, 1)

        if title:
            tc = _assign_cell(ws, r, start_col, title)
            tc.font = st["section_font"]
            ws.row_dimensions[r].height = 20
            r += 1

        header_row = r
        ws.row_dimensions[header_row].height = 24
        for j, h in enumerate(cols):
            c = _assign_cell(ws, header_row, start_col + j, h)
            c.font = st["header_font"]
            c.fill = st["header_fill"]
            c.alignment = st["align_center"]
            c.border = st["header_border"]
        if freeze_header:
            ws.freeze_panes = ws.cell(row=header_row + 1, column=start_col + 1).coordinate

        options = _TableOptions(formats, formulas, total_row, total_formulas, total_label, zebra)
        return self._write_table_body(ws, st, start_col, header_row, cols, rows, options)
