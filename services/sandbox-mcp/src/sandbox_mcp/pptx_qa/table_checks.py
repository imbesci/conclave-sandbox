from __future__ import annotations

from dataclasses import dataclass

from lxml import etree as LET

from sandbox_mcp.pptx_qa.basics import _safe_int
from sandbox_mcp.pptx_qa.master_shapes import _shape_name
from sandbox_mcp.pptx_qa.slide_record import SlideRecord
from sandbox_mcp.pptx_qa.text_size import _estimate_lines
from sandbox_mcp.pptx_templates.shape_reading import _extract_xfrm_bounds
from sandbox_mcp.pptx_templates.xml_names import _NS_A


@dataclass
class TableMeasure:
    height: int = 0
    narrow_columns: int = 0
    overflowing_rows: int = 0


def _check_table(record: SlideRecord, node: LET._Element) -> None:
    table = node.find(f".//{{{_NS_A}}}tbl")
    x, y, w, h = _extract_xfrm_bounds(node)
    if table is None or w <= 0 or h <= 0:
        return
    name = _shape_name(node, "Table")
    measure = _measure_table(table, w, record.scale)
    rect = (x, y, w, max(h, measure.height))
    record.tables.append((name, rect))
    outside = record.inches_outside(rect)
    if outside is not None:
        record.add_issue(
            "high" if outside > 0.12 * record.scale else "medium",
            "out_of_bounds",
            name,
            f"Table extends {outside:.2f} in outside slide bounds",
        )
    if measure.narrow_columns:
        record.add_issue(
            "medium",
            "table_cramped",
            name,
            f"{measure.narrow_columns} narrow column(s) below readable width",
        )
    if measure.overflowing_rows:
        record.add_issue(
            "medium",
            "table_overflow",
            name,
            f"{measure.overflowing_rows} table row(s) have wrapped text taller than row height",
        )


def _measure_table(table: LET._Element, table_w: int, scale: float) -> TableMeasure:
    grid = table.findall(f"{{{_NS_A}}}tblGrid/{{{_NS_A}}}gridCol")
    widths = [w for w in (_safe_int(column.get("w"), 0) for column in grid) if w > 0]
    measure = TableMeasure()
    for row_index, row in enumerate(table.findall(f"{{{_NS_A}}}tr")[:200]):
        row_h = max(0, _safe_int(row.get("h"), 0))
        needed = row_h
        for i, cell in enumerate(row.findall(f"{{{_NS_A}}}tc")[:40]):
            text = "".join(t.text or "" for t in cell.findall(f".//{{{_NS_A}}}t")).strip()
            if not text:
                continue
            width = widths[i] if i < len(widths) else table_w // max(1, len(widths))
            if row_index == 0 and width < int(580_000 * scale) and len(text) >= 8:
                measure.narrow_columns += 1
            needed = max(needed, _cell_height(cell, text, width, scale))
        measure.height += needed
        if row_h > 0 and needed > int(row_h * 1.28):
            measure.overflowing_rows += 1
    return measure


def _cell_height(cell: LET._Element, text: str, width: int, scale: float) -> int:
    props = cell.find(f".//{{{_NS_A}}}rPr")
    size = _safe_int(props.get("sz") if props is not None else None, 0) or int(1100 * scale)
    bold = props is not None and props.get("b") == "1"
    lines = _estimate_lines(text, max(80_000, width - int(160_000 * scale)), size, bold=bold)
    return round((lines * (size / 100.0) * 1.18) * 12_700.0) + int(60_000 * scale)
