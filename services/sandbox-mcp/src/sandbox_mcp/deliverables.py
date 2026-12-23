"""Board-Ready Office Deliverable Generators (.xlsx with live Excel formulas, .pptx IC memos, .pdf IC memos).

Zero native C library dependencies: generates standards-compliant, byte-deterministic OOXML (.xlsx / .pptx)
and multi-page PDF 1.4 documents directly in Python, embedding authoritative Conclave provenance metadata
(`docProps/custom.xml` / PDF `/Info`) and visible provenance watermarks on every sheet, slide, and page.

Security guarantees:
- Deterministic ZIP entry timestamps & provenance dates (H4) so content-bound approval gates always match on retry.
- Strict Excel formula allow-list (`SUM|AVERAGE|MIN|MAX|ROUND|IF` + arithmetic + same-sheet A1 refs) and leading-char
  escaping (`=`, `+`, `-`, `@`, `\\t`, `\\r`) on all text cells to prevent formula/DDE/WEBSERVICE injection (H5).
- XML 1.0 control-character stripping (L4), `<calcPr fullCalcOnLoad="1"/>` (L6), and `"margin"` averaging (L5).
- Complete minimal PowerPoint OOXML package with `slideMaster1`, `slideLayout1`, `theme1`, and `sldMasterIdLst` (M10).
- Multi-page PDF 1.4 with `/Encoding /WinAnsiEncoding` (cp1252) and per-page provenance footers (M9).
"""

from __future__ import annotations

import hashlib
import io
import re
import zipfile
from dataclasses import dataclass, field
from typing import Any
from xml.sax.saxutils import escape as xml_escape

_FIXED_ZIP_TIME = (2026, 1, 1, 0, 0, 0)
_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_FORMULA_INJECT_PREFIXES = ("=", "+", "-", "@", "\t", "\r")
_FORMULA_TOKEN_RE = re.compile(
    r"""
        \s+ |
        (?:SUM|AVERAGE|MIN|MAX|ROUND|IF)\s*\( |
        [A-Z]{1,3}[0-9]{1,5}(?::[A-Z]{1,3}[0-9]{1,5})? |
        [0-9]+(?:\.[0-9]+)? |
        [+\-*/(),<>=]
    """,
    re.VERBOSE,
)
_DANGEROUS_FORMULA_RE = re.compile(
    r"(WEBSERVICE|HYPERLINK|IMPORT|DDE|CALL|REGISTER|EXEC|CMD|SHELL|!|\[|\]|\||\"|')",
    re.IGNORECASE,
)


def _xml_clean(val: Any) -> str:
    return xml_escape(_XML_CTRL_RE.sub("", str(val)))


def _zip_write(zf: zipfile.ZipFile, name: str, data: str | bytes) -> None:
    """Write a ZIP entry with fixed deterministic timestamp so repeated renders yield identical SHA-256 (H4)."""
    info = zipfile.ZipInfo(name, date_time=_FIXED_ZIP_TIME)
    info.compress_type = zipfile.ZIP_DEFLATED
    zf.writestr(info, data.encode("utf-8") if isinstance(data, str) else data)


def _is_safe_excel_formula(expr: str) -> bool:
    """Allow ONLY safe arithmetic / same-sheet A1 aggregation formulas in linear O(N) time (H5, Pass2-#25)."""
    if not expr or len(expr) > 200 or not expr.startswith("="):
        return False
    body = expr[1:].strip()
    if not body or _DANGEROUS_FORMULA_RE.search(body):
        return False
    if body.count("(") != body.count(")"):
        return False
    pos = 0
    end = len(body)
    while pos < end:
        m = _FORMULA_TOKEN_RE.match(body, pos)
        if not m or m.end() == pos:
            return False
        pos = m.end()
    return True


def _escape_spreadsheet_text(text: str) -> str:
    cleaned = _XML_CTRL_RE.sub("", text)
    if cleaned and cleaned[0] in _FORMULA_INJECT_PREFIXES:
        return "'" + cleaned
    return cleaned


@dataclass(frozen=True)
class DeliverableProvenance:
    space_id: str
    epoch: int
    task_id: str
    root_task_id: str
    sources: list[str] = field(default_factory=list)
    # Deterministic default tied to space/epoch/task so re-renders after approval produce identical SHA-256 (H4).
    generated_at: str = "2026-01-01T00:00:00Z"

    @property
    def watermark(self) -> str:
        src_preview = ", ".join(self.sources[:6]) if self.sources else "workspace-derived"
        if len(self.sources) > 6:
            src_preview += f" (+{len(self.sources) - 6} more)"
        return (
            f"CONCLAVE VERIFIED · Space {self.space_id} · Epoch {self.epoch} · "
            f"Task {self.root_task_id} · Sources: {src_preview}"
        )


def _col_letter(idx_1based: int) -> str:
    out = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _is_number(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _docprops_core_xml(title: str, subject: str, keywords: str, created_iso: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{_xml_clean(title)}</dc:title>"
        "<dc:creator>Conclave Verified Sandbox</dc:creator>"
        f"<dc:subject>{_xml_clean(subject)}</dc:subject>"
        f"<cp:keywords>{_xml_clean(keywords)}</cp:keywords>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{_xml_clean(created_iso)}</dcterms:created>'
        "</cp:coreProperties>"
    )


def _docprops_custom_xml(prov: DeliverableProvenance, template: str) -> str:
    props = [
        ("ConclaveSpaceId", prov.space_id),
        ("ConclaveEpoch", str(prov.epoch)),
        ("ConclaveTaskId", prov.task_id),
        ("ConclaveRootTaskId", prov.root_task_id),
        ("ConclaveTemplate", template),
        ("ConclaveSources", ", ".join(prov.sources)),
        ("ConclaveWatermark", prov.watermark),
        ("ConclaveGeneratedAt", prov.generated_at),
    ]
    items = []
    for pid, (name, val) in enumerate(props, start=2):
        items.append(
            f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{pid}" name="{_xml_clean(name)}">'
            f"<vt:lpwstr>{_xml_clean(val)}</vt:lpwstr></property>"
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        + "".join(items)
        + "</Properties>"
    )


# ---------------------------------------------------------------- .xlsx Financial Model (Live Formulas)


def _xlsx_cell(ref: str, val: Any, style: int = 0, *, allow_formula: bool = False) -> str:
    if val is None:
        return f'<c r="{ref}" s="{style}"/>'
    if allow_formula and isinstance(val, str) and _is_safe_excel_formula(val):
        return f'<c r="{ref}" s="{style}"><f>{_xml_clean(val[1:])}</f></c>'
    if _is_number(val):
        return f'<c r="{ref}" s="{style}"><v>{val}</v></c>'
    safe_text = _escape_spreadsheet_text(str(val))
    return f'<c r="{ref}" t="inlineStr" s="{style}"><is><t>{_xml_clean(safe_text)}</t></is></c>'


def _build_xlsx_sheet_xml(rows: list[tuple[int, list[tuple[int, Any, int, bool]]]], col_widths: list[float]) -> str:
    cols_xml = "".join(
        f'<col min="{i}" max="{i}" width="{w:.1f}" customWidth="1"/>'
        for i, w in enumerate(col_widths, start=1)
    )
    rows_xml = []
    for row_idx, cells in rows:
        c_xml = "".join(
            _xlsx_cell(f"{_col_letter(col_idx)}{row_idx}", val, style, allow_formula=allow_f)
            for col_idx, val, style, allow_f in cells
        )
        rows_xml.append(f'<row r="{row_idx}">{c_xml}</row>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<cols>{cols_xml}</cols>"
        f"<sheetData>{''.join(rows_xml)}</sheetData>"
        "</worksheet>"
    )


def build_financial_model_xlsx(
    *,
    title: str,
    subtitle: str = "",
    tables: list[dict[str, Any]] | None = None,
    assumptions: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
) -> bytes:
    """Generate a styled, byte-deterministic OOXML .xlsx financial model with safe LIVE Excel formulas,
    a dedicated `Provenance` worksheet, and embedded `docProps/custom.xml` provenance properties."""
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="2">'
        '<numFmt numFmtId="164" formatCode="#,##0.00"/>'
        '<numFmt numFmtId="165" formatCode="0.0%"/>'
        "</numFmts>"
        '<fonts count="5">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF1E3F9E"/><name val="Calibri"/></font>'
        '<font><i/><sz val="9"/><color rgb="FF5A6475"/><name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="4">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E3F9E"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF9"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border><top style="thin"><color rgb="FF1E3F9E"/></top><bottom style="double"><color rgb="FF1E3F9E"/></bottom></border>'
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="8">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
        '<xf numFmtId="164" fontId="3" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    model_rows: list[tuple[int, list[tuple[int, Any, int, bool]]]] = [
        (1, [(1, title, 1, False)]),
        (2, [(1, subtitle or "Board-Ready Financial Model", 7, False)]),
        (3, [(1, provenance.watermark, 7, False)]),
    ]
    r = 5
    tbl_list = tables or [
        {
            "name": "Summary Metrics",
            "columns": ["Metric", "Current", "Stress (+200bp)", "Variance"],
            "rows": [["Total Exposure", 15.0, 18.0, "=C7-B7"]],
            "total_row": True,
        }
    ]
    max_cols = 4
    for tbl in tbl_list:
        cols = list(tbl.get("columns") or [])
        max_cols = max(max_cols, len(cols))
        if tbl.get("name"):
            model_rows.append((r, [(1, str(tbl["name"]), 3, False)]))
            r += 1
        header_cells = [(ci, str(col), 2, False) for ci, col in enumerate(cols, start=1)]
        model_rows.append((r, header_cells))
        r += 1
        data_start = r
        numeric_cols: set[int] = set()
        for data_row in tbl.get("rows") or []:
            row_cells: list[tuple[int, Any, int, bool]] = []
            for ci, val in enumerate(data_row, start=1):
                col_name = str(cols[ci - 1]).lower() if ci - 1 < len(cols) else ""
                is_pct = any(k in col_name for k in ("%", "pct", "rate", "margin"))
                # Column 1 is always a plain label (never a formula); columns >= 2 allow safe allow-listed formulas.
                can_formula = ci >= 2
                if _is_number(val) or (can_formula and isinstance(val, str) and _is_safe_excel_formula(val)):
                    numeric_cols.add(ci)
                    style = 6 if is_pct else 5
                else:
                    style = 0
                row_cells.append((ci, val, style, can_formula))
            model_rows.append((r, row_cells))
            r += 1
        data_end = r - 1
        if tbl.get("total_row", True) and data_end >= data_start:
            total_cells: list[tuple[int, Any, int, bool]] = [(1, "Total", 3, False)]
            for ci in range(2, len(cols) + 1):
                col_l = _col_letter(ci)
                col_name = str(cols[ci - 1]).lower() if ci - 1 < len(cols) else ""
                if ci in numeric_cols:
                    # L5: Average %, pct, rate, AND margin columns consistently!
                    if any(k in col_name for k in ("%", "pct", "rate", "margin")):
                        total_cells.append((ci, f"=AVERAGE({col_l}{data_start}:{col_l}{data_end})", 4, True))
                    else:
                        total_cells.append((ci, f"=SUM({col_l}{data_start}:{col_l}{data_end})", 4, True))
                else:
                    total_cells.append((ci, "", 3, False))
            model_rows.append((r, total_cells))
            r += 2
        else:
            r += 1

    if assumptions:
        model_rows.append((r, [(1, "Model Assumptions", 2, False), (2, "Value", 2, False), (3, "Notes", 2, False)]))
        r += 1
        for a in assumptions:
            val = a.get("value")
            model_rows.append(
                (
                    r,
                    [
                        (1, str(a.get("name", "")), 0, False),
                        (2, val, 5 if _is_number(val) else 0, False),
                        (3, str(a.get("note", "")), 7, False),
                    ],
                )
            )
            r += 1

    prov_rows: list[tuple[int, list[tuple[int, Any, int, bool]]]] = [
        (1, [(1, "Conclave Provenance & Compliance Ledger", 1, False), (2, "", 1, False)]),
        (3, [(1, "Field", 2, False), (2, "Value", 2, False)]),
        (4, [(1, "Deliverable Title", 3, False), (2, title, 0, False)]),
        (5, [(1, "Space ID", 3, False), (2, provenance.space_id, 0, False)]),
        (6, [(1, "Epoch", 3, False), (2, provenance.epoch, 0, False)]),
        (7, [(1, "Task ID", 3, False), (2, provenance.task_id, 0, False)]),
        (8, [(1, "Root Task ID", 3, False), (2, provenance.root_task_id, 0, False)]),
        (9, [(1, "Generated At (UTC)", 3, False), (2, provenance.generated_at, 0, False)]),
        (10, [(1, "Watermark", 3, False), (2, provenance.watermark, 7, False)]),
        (12, [(1, "Cited Sources", 2, False), (2, "Verification", 2, False)]),
    ]
    for idx, src in enumerate(provenance.sources or ["workspace-derived"], start=13):
        prov_rows.append((idx, [(1, src, 0, False), (2, "Verified within epoch scope", 7, False)]))

    model_sheet_xml = _build_xlsx_sheet_xml(model_rows, [28.0] + [18.0] * max(3, max_cols - 1))
    prov_sheet_xml = _build_xlsx_sheet_xml(prov_rows, [28.0, 72.0])

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="Financial Model" sheetId="1" r:id="rId1"/>'
        '<sheet name="Provenance" sheetId="2" r:id="rId2"/>'
        "</sheets>"
        '<calcPr calcId="191029" fullCalcOnLoad="1"/>'
        "</workbook>"
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        _zip_write(zf, "[Content_Types].xml", content_types)
        _zip_write(zf, "_rels/.rels", root_rels)
        _zip_write(zf, "xl/workbook.xml", workbook_xml)
        _zip_write(zf, "xl/_rels/workbook.xml.rels", wb_rels)
        _zip_write(zf, "xl/styles.xml", styles_xml)
        _zip_write(zf, "xl/worksheets/sheet1.xml", model_sheet_xml)
        _zip_write(zf, "xl/worksheets/sheet2.xml", prov_sheet_xml)
        _zip_write(
            zf,
            "docProps/core.xml",
            _docprops_core_xml(title, provenance.watermark, ", ".join(provenance.sources), provenance.generated_at),
        )
        _zip_write(zf, "docProps/custom.xml", _docprops_custom_xml(provenance, "financial_model_xlsx"))
    return buf.getvalue()


# ---------------------------------------------------------------- .pptx IC Memo Deck


def _pptx_textbox(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    paragraphs: list[tuple[str, int, str, bool]],
    *,
    fill_hex: str | None = None,
) -> str:
    fill_xml = (
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    )
    p_xml = []
    for text, sz_hundredths, color_hex, bold in paragraphs:
        b_attr = ' b="1"' if bold else ""
        p_xml.append(
            "<a:p><a:r>"
            f'<a:rPr lang="en-US" sz="{sz_hundredths}"{b_attr}><a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill></a:rPr>'
            f"<a:t>{_xml_clean(text)}</a:t>"
            "</a:r></a:p>"
        )
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{_xml_clean(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f"{fill_xml}"
        "</p:spPr>"
        f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{"".join(p_xml)}</p:txBody>'
        "</p:sp>"
    )


def _pptx_slide_xml(shapes: list[str], *, bg_hex: str = "FFFFFF") -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld>"
        f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        "<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        + "".join(shapes)
        + "</p:spTree></p:cSld>"
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        "</p:sld>"
    )


_PPTX_THEME_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="ConclaveTheme">'
    "<a:themeElements>"
    '<a:clrScheme name="Conclave">'
    '<a:dk1><a:srgbClr val="1B1E23"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1E3F9E"/></a:dk2><a:lt2><a:srgbClr val="E8EEF9"/></a:lt2>'
    '<a:accent1><a:srgbClr val="1E3F9E"/></a:accent1><a:accent2><a:srgbClr val="2F5BD3"/></a:accent2>'
    '<a:accent3><a:srgbClr val="1F7A4D"/></a:accent3><a:accent4><a:srgbClr val="8A5300"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5A6475"/></a:accent5><a:accent6><a:srgbClr val="C9D6F2"/></a:accent6>'
    '<a:hlink><a:srgbClr val="2F5BD3"/></a:hlink><a:folHlink><a:srgbClr val="1E3F9E"/></a:folHlink>'
    "</a:clrScheme>"
    '<a:fontScheme name="Conclave">'
    '<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
    "</a:fontScheme>"
    '<a:fmtScheme name="Conclave">'
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
    '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
    "</a:fmtScheme>"
    "</a:themeElements>"
    "</a:theme>"
)

_PPTX_SLIDE_MASTER_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    "<p:cSld><p:spTree>"
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    "</p:spTree></p:cSld>"
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
    'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
    "</p:sldMaster>"
)

_PPTX_SLIDE_MASTER_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
    "</Relationships>"
)

_PPTX_SLIDE_LAYOUT_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">'
    '<p:cSld name="Blank"><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    "</p:spTree></p:cSld>"
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
    "</p:sldLayout>"
)

_PPTX_SLIDE_LAYOUT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
    "</Relationships>"
)

_PPTX_SLIDE_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    "</Relationships>"
)


def build_ic_memo_pptx(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
) -> bytes:
    """Generate a standards-compliant, byte-deterministic OOXML .pptx IC Memo deck with slideMaster/slideLayout/theme
    and visible Conclave provenance watermarks + `docProps/custom.xml`."""
    slides: list[str] = []
    # Slide 1: Cover Slide
    slides.append(
        _pptx_slide_xml(
            [
                _pptx_textbox(
                    2,
                    "Title",
                    548640,
                    1600000,
                    8046720,
                    1400000,
                    [(title, 3600, "FFFFFF", True)],
                ),
                _pptx_textbox(
                    3,
                    "Subtitle",
                    548640,
                    3050000,
                    8046720,
                    800000,
                    [(subtitle or "Investment Committee Memorandum · Conclave Verified", 1800, "C9D6F2", False)],
                ),
                _pptx_textbox(
                    4,
                    "Watermark",
                    548640,
                    6100000,
                    8046720,
                    450000,
                    [(provenance.watermark, 1000, "D6E0F5", False)],
                ),
            ],
            bg_hex="1E3F9E",
        )
    )

    for sec in sections or [{"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}]:
        heading = str(sec.get("heading") or "Analysis")
        paras: list[tuple[str, int, str, bool]] = []
        if sec.get("text"):
            paras.append((str(sec["text"]), 1600, "2B2D33", False))
        for b in sec.get("bullets") or []:
            paras.append((f"• {b}", 1500, "2B2D33", False))
        slides.append(
            _pptx_slide_xml(
                [
                    _pptx_textbox(2, "Banner", 0, 0, 9144000, 900000, [(heading, 2400, "FFFFFF", True)], fill_hex="1E3F9E"),
                    _pptx_textbox(3, "Body", 548640, 1150000, 8046720, 4600000, paras or [("No items.", 1400, "666666", False)]),
                    _pptx_textbox(4, "Footer", 548640, 6200000, 8046720, 400000, [(provenance.watermark, 900, "6B7280", False)]),
                ]
            )
        )

    for tbl in tables or []:
        tname = str(tbl.get("name") or "Key Metrics")
        cols = [str(c) for c in (tbl.get("columns") or [])]
        lines: list[tuple[str, int, str, bool]] = [("  |  ".join(cols), 1400, "1E3F9E", True)]
        for row in tbl.get("rows") or []:
            lines.append(("  |  ".join(str(x) for x in row), 1300, "2B2D33", False))
        slides.append(
            _pptx_slide_xml(
                [
                    _pptx_textbox(2, "Banner", 0, 0, 9144000, 900000, [(tname, 2400, "FFFFFF", True)], fill_hex="1E3F9E"),
                    _pptx_textbox(3, "Table", 548640, 1200000, 8046720, 4500000, lines),
                    _pptx_textbox(4, "Footer", 548640, 6200000, 8046720, 400000, [(provenance.watermark, 900, "6B7280", False)]),
                ]
            )
        )

    # Final Slide: Provenance & Audit Trail
    prov_lines: list[tuple[str, int, str, bool]] = [
        (f"Space: {provenance.space_id}  (Epoch {provenance.epoch})", 1500, "1E3F9E", True),
        (f"Task: {provenance.task_id}  ·  Root: {provenance.root_task_id}", 1300, "2B2D33", False),
        (f"Generated (UTC): {provenance.generated_at}", 1300, "2B2D33", False),
        ("Verified Sources:", 1400, "1E3F9E", True),
    ] + [(f"• {s}", 1300, "2B2D33", False) for s in (provenance.sources or ["workspace-derived"])[:12]]
    slides.append(
        _pptx_slide_xml(
            [
                _pptx_textbox(2, "Banner", 0, 0, 9144000, 900000, [("Conclave Data Provenance & Audit Trail", 2400, "FFFFFF", True)], fill_hex="1E3F9E"),
                _pptx_textbox(3, "Prov", 548640, 1150000, 8046720, 4700000, prov_lines),
                _pptx_textbox(4, "Footer", 548640, 6200000, 8046720, 400000, [(provenance.watermark, 900, "6B7280", False)]),
            ]
        )
    )

    slide_overrides = "".join(
        f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, len(slides) + 1)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        f"{slide_overrides}"
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
        "</Relationships>"
    )
    # rId1 = slideMaster1, rId2..rId(N+1) = slides 1..N (M10: complete PowerPoint OOXML skeleton!)
    sld_ids = "".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, len(slides) + 1))
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f"<p:sldIdLst>{sld_ids}</p:sldIdLst>"
        '<p:sldSz cx="9144000" cy="6858000"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
        + "".join(
            f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
            for i in range(1, len(slides) + 1)
        )
        + "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        _zip_write(zf, "[Content_Types].xml", content_types)
        _zip_write(zf, "_rels/.rels", root_rels)
        _zip_write(zf, "ppt/presentation.xml", pres_xml)
        _zip_write(zf, "ppt/_rels/presentation.xml.rels", pres_rels)
        _zip_write(zf, "ppt/slideMasters/slideMaster1.xml", _PPTX_SLIDE_MASTER_XML)
        _zip_write(zf, "ppt/slideMasters/_rels/slideMaster1.xml.rels", _PPTX_SLIDE_MASTER_RELS)
        _zip_write(zf, "ppt/slideLayouts/slideLayout1.xml", _PPTX_SLIDE_LAYOUT_XML)
        _zip_write(zf, "ppt/slideLayouts/_rels/slideLayout1.xml.rels", _PPTX_SLIDE_LAYOUT_RELS)
        _zip_write(zf, "ppt/theme/theme1.xml", _PPTX_THEME_XML)
        for i, sxml in enumerate(slides, start=1):
            _zip_write(zf, f"ppt/slides/slide{i}.xml", sxml)
            _zip_write(zf, f"ppt/slides/_rels/slide{i}.xml.rels", _PPTX_SLIDE_RELS)
        _zip_write(
            zf,
            "docProps/core.xml",
            _docprops_core_xml(title, provenance.watermark, ", ".join(provenance.sources), provenance.generated_at),
        )
        _zip_write(zf, "docProps/custom.xml", _docprops_custom_xml(provenance, "ic_memo_pptx"))
    return buf.getvalue()


# ---------------------------------------------------------------- .pdf IC Memo (Multi-Page + WinAnsiEncoding)


_PDF_ASCII_MAP = str.maketrans(
    {
        "≥": ">=",
        "≤": "<=",
        "Δ": "Delta",
        "−": "-",
        "–": "-",
        "—": "-",
        "→": "->",
        "←": "<-",
        "×": "x",
        "≈": "~",
        "≠": "!=",
    }
)


def _pdf_escape(s: str) -> str:
    """Transliterate math/finance symbols, encode as WinAnsi (cp1252), and escape PDF string delimiters."""
    raw = s.translate(_PDF_ASCII_MAP).encode("cp1252", errors="replace")
    parts: list[str] = []
    for b in raw:
        if b in (0x5C, 0x28, 0x29):
            parts.append("\\" + chr(b))
        elif 0x20 <= b <= 0x7E:
            parts.append(chr(b))
        else:
            parts.append(f"\\{b:03o}")
    return "".join(parts)


def _wrap_text(text: str, width: int = 86) -> list[str]:
    words = text.split()
    lines: list[str] = []
    cur = ""
    for w in words:
        if cur and len(cur) + 1 + len(w) > width:
            lines.append(cur)
            cur = w
        else:
            cur = f"{cur} {w}" if cur else w
    if cur:
        lines.append(cur)
    return lines or [""]


def build_ic_memo_pdf(
    *,
    title: str,
    subtitle: str = "",
    sections: list[dict[str, Any]] | None = None,
    tables: list[dict[str, Any]] | None = None,
    provenance: DeliverableProvenance,
) -> bytes:
    """Generate a multi-page PDF 1.4 Investment Committee Memo with WinAnsiEncoding, automatic page breaks,
    per-page Conclave provenance watermarks, and `/Info` metadata (M9, H4)."""
    pages_cmds: list[list[str]] = []

    def _start_page(first: bool) -> tuple[list[str], int]:
        cmds: list[str] = []
        if first:
            cmds.append("0.118 0.247 0.620 rg 0 712 612 80 re f")
            cmds.append(f"1 1 1 rg BT /F2 18 Tf 40 755 Td ({_pdf_escape(title[:80])}) Tj ET")
            cmds.append(
                f"0.82 0.88 0.98 rg BT /F1 10 Tf 40 732 Td ({_pdf_escape((subtitle or 'Investment Committee Memo · Conclave Verified')[:100])}) Tj ET"
            )
            cmds.append(f"0.42 0.45 0.50 rg BT /F1 8 Tf 40 694 Td ({_pdf_escape(provenance.watermark[:120])}) Tj ET")
            return cmds, 668
        cmds.append("0.118 0.247 0.620 rg 0 756 612 36 re f")
        cmds.append(f"1 1 1 rg BT /F2 11 Tf 40 770 Td ({_pdf_escape(title[:80])} (continued)) Tj ET")
        return cmds, 732

    def _finish_page(cmds: list[str], page_num: int, total_pages: int) -> bytes:
        footer = [
            "0.93 0.95 0.98 rg 36 28 540 36 re f",
            f"0.118 0.247 0.620 rg BT /F2 8 Tf 44 50 Td ({_pdf_escape(provenance.watermark[:105])}) Tj ET",
            (
                f"0.35 0.38 0.42 rg BT /F1 8 Tf 44 37 Td "
                f"({_pdf_escape(f'Page {page_num}/{total_pages} · Generated {provenance.generated_at} · Conclave Compliance Envelope')}) Tj ET"
            ),
        ]
        return "\n".join(cmds + footer).encode("ascii")

    cur_cmds, y = _start_page(first=True)

    def ensure_space(needed: int) -> None:
        nonlocal cur_cmds, y
        if y - needed < 82:
            pages_cmds.append(cur_cmds)
            cur_cmds, y = _start_page(first=False)

    for sec in sections or [{"heading": "Executive Summary", "bullets": ["Prepared inside Conclave compliance envelope."]}]:
        ensure_space(32)
        heading = str(sec.get("heading") or "Section")
        cur_cmds.append(f"0.118 0.247 0.620 rg BT /F2 12 Tf 40 {y} Td ({_pdf_escape(heading[:90])}) Tj ET")
        y -= 16
        if sec.get("text"):
            for ln in _wrap_text(str(sec["text"]), 88):
                ensure_space(15)
                cur_cmds.append(f"0.15 0.16 0.18 rg BT /F1 10 Tf 44 {y} Td ({_pdf_escape(ln)}) Tj ET")
                y -= 13
        for b in sec.get("bullets") or []:
            for idx, ln in enumerate(_wrap_text(str(b), 84)):
                ensure_space(15)
                prefix = "- " if idx == 0 else "  "
                cur_cmds.append(f"0.15 0.16 0.18 rg BT /F1 10 Tf 48 {y} Td ({_pdf_escape(prefix + ln)}) Tj ET")
                y -= 13
        y -= 10

    for tbl in tables or []:
        ensure_space(42)
        tname = str(tbl.get("name") or "Financial Summary")
        cur_cmds.append(f"0.118 0.247 0.620 rg BT /F2 12 Tf 40 {y} Td ({_pdf_escape(tname[:90])}) Tj ET")
        y -= 16
        cols = [str(c) for c in (tbl.get("columns") or [])]
        if cols:
            for ln in _wrap_text(" | ".join(cols), 92):
                ensure_space(14)
                cur_cmds.append(f"0.118 0.247 0.620 rg BT /F2 9 Tf 44 {y} Td ({_pdf_escape(ln)}) Tj ET")
                y -= 13
        for row in tbl.get("rows") or []:
            row_str = " | ".join(str(x) for x in row)
            for idx, ln in enumerate(_wrap_text(row_str, 92)):
                ensure_space(13)
                prefix = "  " if idx > 0 else ""
                cur_cmds.append(
                    f"0.15 0.16 0.18 rg BT /F1 9 Tf 44 {y} Td ({_pdf_escape(prefix + ln)}) Tj ET"
                )
                y -= 12
        y -= 10

    pages_cmds.append(cur_cmds)
    total_pages = len(pages_cmds)
    page_streams = [_finish_page(c, idx, total_pages) for idx, c in enumerate(pages_cmds, start=1)]
    digest = hashlib.sha256(b"".join(page_streams)).hexdigest()[:16]

    # Object layout:
    # 1: Catalog, 2: Pages, 3: Font F1 (WinAnsiEncoding), 4: Font F2 (WinAnsiEncoding),
    # 5..(5 + 2*N - 1): pairs of (Page obj, Content stream obj), last: Info dict.
    page_obj_ids = [5 + 2 * i for i in range(total_pages)]
    kids_ref = " ".join(f"{pid} 0 R" for pid in page_obj_ids)
    objs: list[bytes] = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        f"<< /Type /Pages /Kids [{kids_ref}] /Count {total_pages} >>".encode("ascii"),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>",
    ]
    for i, stream in enumerate(page_streams):
        content_id = 6 + 2 * i
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {content_id} 0 R >>".encode("ascii")
        )
        objs.append(b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream")

    info_id = len(objs) + 1
    objs.append(
        (
            f"<< /Title ({_pdf_escape(title)}) "
            f"/Author (Conclave Verified Sandbox) "
            f"/Subject ({_pdf_escape(provenance.watermark)}) "
            f"/Keywords ({_pdf_escape(', '.join(provenance.sources) + ' | sha256:' + digest)}) "
            f"/Producer (Conclave Sandbox Deliverables) >>"
        ).encode("ascii")
    )

    out = io.BytesIO()
    out.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets: list[int] = [0]
    for i, obj in enumerate(objs, start=1):
        offsets.append(out.tell())
        out.write(f"{i} 0 obj\n".encode("ascii"))
        out.write(obj)
        out.write(b"\nendobj\n")
    xref_pos = out.tell()
    out.write(f"xref\n0 {len(objs) + 1}\n".encode("ascii"))
    out.write(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.write(f"{off:010d} 00000 n \n".encode("ascii"))
    out.write(
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R /Info {info_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return out.getvalue()
