from __future__ import annotations

import csv
import html as html_mod
import io
from typing import Any, Literal

import duke_sheets

from sandbox_mcp.office.docx.inspecting import export_docx_html, inspect_docx
from sandbox_mcp.office.limits import MAX_EXPORT_CHARS
from sandbox_mcp.office.pptx.inspecting import export_pptx_html, inspect_pptx
from sandbox_mcp.office.sanitizing.package import detect_office_family
from sandbox_mcp.office.xlsx.cells import _calc_stats_dict, _resolve_duke_sheet
from sandbox_mcp.office.xlsx.inspecting import _open_csv, inspect_xlsx
from sandbox_mcp.office.xml_basics import escape_spreadsheet_text


def inspect_office(
    data: bytes,
    *,
    filename: str | None = None,
    sheet_name: str | None = None,
    include_revisions: bool = True,
    include_notes: bool = True,
    export_html: bool = False,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    template_only: bool = False,
) -> dict[str, Any]:
    family = detect_office_family(data, filename)
    if family == "excel":
        return inspect_xlsx(data, filename=filename, sheet_name=sheet_name)
    if family == "word":
        return inspect_docx(
            data,
            include_revisions=include_revisions,
            export_html=export_html,
            table_format=table_format,
        )
    return inspect_pptx(
        data,
        include_notes=include_notes,
        export_html=export_html,
        table_format=table_format,
        template_only=template_only,
    )


def export_office_content(
    data: bytes,
    *,
    filename: str | None = None,
    table_format: Literal["html", "markdown", "csv"] = "markdown",
    include_revisions: bool = False,
    include_notes: bool = True,
    sheet_name: str | None = None,
) -> dict[str, Any]:
    family = detect_office_family(data, filename)
    if family == "word":
        return export_docx_html(data, table_format=table_format, include_revisions=include_revisions)
    if family == "powerpoint":
        return export_pptx_html(data, table_format=table_format, include_notes=include_notes)

    if (filename or "").lower().endswith(".csv"):
        wb = _open_csv(data)
    else:
        wb = duke_sheets.Workbook.from_bytes(data)
    calc_stats = _calc_stats_dict(wb.calculate())
    targets = [sheet_name] if sheet_name else list(wb.sheet_names)
    sections_out: list[str] = []
    for sname in targets:
        ws = _resolve_duke_sheet(wb, sname)
        ur = ws.used_range
        if ur is None:
            continue
        r0, c0, r1, c1 = ur
        rows_str: list[list[str]] = []
        for r in range(r0, min(r1 + 1, r0 + 500)):
            vals = [ws.get_formatted_value_at(r, c) or "" for c in range(c0, min(c1 + 1, c0 + 50))]
            rows_str.append(vals)
        if not rows_str:
            continue

        if table_format == "csv":
            sbuf = io.StringIO()
            writer = csv.writer(sbuf, quoting=csv.QUOTE_MINIMAL)
            for row in rows_str:
                writer.writerow([escape_spreadsheet_text(v) for v in row])
            sections_out.append(f"# {ws.name}\n{sbuf.getvalue().rstrip()}")
        elif table_format == "html":
            h_lines = [f"<h2>{html_mod.escape(ws.name)}</h2>", "<table>"]
            for r_off, row in enumerate(rows_str):
                tag = "th" if r_off == 0 else "td"
                cells_h = "".join(f"<{tag}>{html_mod.escape(v)}</{tag}>" for v in row)
                h_lines.append(f"<tr>{cells_h}</tr>")
            h_lines.append("</table>")
            sections_out.append("\n".join(h_lines))
        else:
            m_lines = [f"## {ws.name}"]
            for r_off, row in enumerate(rows_str):
                escaped_cells = [v.replace("|", "\\|").replace("\n", " ") for v in row]
                m_lines.append("| " + " | ".join(escaped_cells) + " |")
                if r_off == 0:
                    m_lines.append("| " + " | ".join("---" for _ in escaped_cells) + " |")
            sections_out.append("\n".join(m_lines))

    joined = "\n\n".join(sections_out)
    return {
        "family": "excel",
        "processor": "extend-hq/duke-sheets",
        "sheet_names": list(wb.sheet_names),
        "calculation": calc_stats,
        "content": joined[:MAX_EXPORT_CHARS],
        "total_chars": len(joined),
        "truncated": len(joined) > MAX_EXPORT_CHARS,
    }
