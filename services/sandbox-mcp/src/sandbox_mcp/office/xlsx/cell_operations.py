from __future__ import annotations

from typing import Any

from sandbox_mcp.office.xlsx.cells import _set_guarded_cell
from sandbox_mcp.office.xlsx.styles import _normalize_duke_style
from sandbox_mcp.office.xml_basics import col_letter


class _OpSpec(dict):
    """One operation, which names itself and the field when a required one is missing."""

    def __init__(self, index: int, spec: Any) -> None:
        if not isinstance(spec, dict):
            raise ValueError(f"operation {index} must be an object with an `op`, not {type(spec).__name__}")
        super().__init__(spec)
        self.index = index

    def __missing__(self, key: str) -> Any:
        given = ", ".join(sorted(str(k) for k in self if k != "op"))[:200] or "none"
        raise ValueError(
            f"operation {self.index} ({self.get('op')}) is missing `{key}`; fields given: {given}"
        )


def _apply_set_cell(
    existing_safe_names: set[str],
    internal_to_final: dict[str, str],
    neutralized_formulas: list[dict[str, str]],
    applied: list[dict[str, Any]],
    idx,
    op_spec,
    _resolve_logical_sheet,
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    cell = str(op_spec["cell"]).strip().upper()
    allow_f = bool(op_spec.get("allow_formula", True))
    wrote_f = _set_guarded_cell(
        ws,
        cell,
        op_spec.get("value"),
        allow_formula=allow_f,
        allowed_names=existing_safe_names,
        neutralized=neutralized_formulas,
    )
    if op_spec.get("style"):
        ws.set_cell_style(cell, _normalize_duke_style(op_spec["style"]))
    applied.append(
        {
            "index": idx,
            "op": "set_cell",
            "sheet": internal_to_final.get(ws.name, ws.name),
            "cell": cell,
            "formula": wrote_f,
        }
    )


def _apply_set_cells(
    existing_safe_names: set[str],
    internal_to_final: dict[str, str],
    neutralized_formulas: list[dict[str, str]],
    applied: list[dict[str, Any]],
    idx,
    op_spec,
    op,
    _resolve_logical_sheet,
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    cells = op_spec.get("cells") or {}
    allow_f = bool(op_spec.get("allow_formula", True))
    before_n = len(neutralized_formulas)
    for cell_ref, val in cells.items():
        _set_guarded_cell(
            ws,
            str(cell_ref).strip().upper(),
            val,
            allow_formula=allow_f,
            allowed_names=existing_safe_names,
            neutralized=neutralized_formulas,
        )
    applied.append(
        {
            "index": idx,
            "op": op,
            "sheet": internal_to_final.get(ws.name, ws.name),
            "count": len(cells),
            "neutralized": len(neutralized_formulas) - before_n,
        }
    )


def _apply_append_rows(
    existing_safe_names: set[str],
    internal_to_final: dict[str, str],
    neutralized_formulas: list[dict[str, str]],
    applied: list[dict[str, Any]],
    idx,
    op_spec,
    op,
    _resolve_logical_sheet,
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    rows = op_spec.get("rows") or []
    allow_f = bool(op_spec.get("allow_formulas", True))
    start_col = int(op_spec.get("start_col", 1))
    ur = ws.used_range
    next_row = (ur[2] + 2) if ur is not None else 1
    before_n = len(neutralized_formulas)
    for r_off, row_vals in enumerate(rows):
        for c_off, val in enumerate(row_vals):
            ref = f"{col_letter(start_col + c_off)}{next_row + r_off}"
            _set_guarded_cell(
                ws,
                ref,
                val,
                allow_formula=allow_f and c_off > 0,
                allowed_names=existing_safe_names,
                neutralized=neutralized_formulas,
            )
    applied.append(
        {
            "index": idx,
            "op": op,
            "sheet": internal_to_final.get(ws.name, ws.name),
            "rows_added": len(rows),
            "start_row": next_row,
            "neutralized": len(neutralized_formulas) - before_n,
        }
    )


def _apply_format_range(
    internal_to_final: dict[str, str], applied: list[dict[str, Any]], idx, op_spec, op, _resolve_logical_sheet
) -> None:
    ws = _resolve_logical_sheet(op_spec.get("sheet"))
    if op_spec.get("range"):
        rng = str(op_spec["range"]).strip().upper()
        ws.set_range_style(rng, {"fill": {"fill_type": "none"}})
        applied.append(
            {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng}
        )
    elif op_spec.get("cell"):
        cell = str(op_spec["cell"]).strip().upper()
        ws.set_cell_style(cell, {"fill": {"fill_type": "none"}})
        applied.append(
            {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "cell": cell}
        )
    else:
        ur = ws.used_range
        if ur is not None:
            rng = f"{col_letter(ur[1] + 1)}{ur[0] + 1}:{col_letter(ur[3] + 1)}{ur[2] + 1}"
            ws.set_range_style(rng, {"fill": {"fill_type": "none"}})
        else:
            rng = ""
        applied.append(
            {"index": idx, "op": op, "sheet": internal_to_final.get(ws.name, ws.name), "range": rng}
        )
