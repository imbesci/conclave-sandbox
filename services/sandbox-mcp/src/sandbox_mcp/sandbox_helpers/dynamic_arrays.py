from __future__ import annotations

import os

from sandbox_mcp.sandbox_helpers.formula_parts import _lex_formula_parts
from sandbox_mcp.sandbox_helpers.formula_rules import _DYNAMIC_ARRAY_FUNCS


def _uses_dynamic_array_func(expr: str) -> bool:
    """Return True if a normalized Excel formula invokes any dynamic-array function (`FILTER`, `SORT`,
    `UNIQUE`, `SEQUENCE`, `ANCHORARRAY`, etc.) that requires OOXML `t="array"` + `cm="1"` + `xl/metadata.xml`."""
    if not isinstance(expr, str) or not expr.startswith("="):
        return False
    toks = _lex_formula_parts(expr[1:])
    n = len(toks)
    for i, (kind, text) in enumerate(toks):
        if kind != "IDENT":
            continue
        k = i + 1
        while k < n and toks[k][0] == "WS":
            k += 1
        if k < n and toks[k] == ("PUNCT", "("):
            base = text.upper().removeprefix("_XLFN._XLWS.").removeprefix("_XLFN.")
            if base in _DYNAMIC_ARRAY_FUNCS:
                return True
    return False


_DA_METADATA_XML = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    b' xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    b'<metadataTypes count="1">'
    b'<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1"'
    b' merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'
    b"</metadataTypes>"
    b'<futureMetadata name="XLDAPR" count="1">'
    b"<bk><extLst>"
    b'<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    b'<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>'
    b"</ext></extLst></bk>"
    b"</futureMetadata>"
    b'<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
    b"</metadata>"
)


def _add_metadata_content_type(path: str, ns_ct, entries, by_name, _parse, _dump) -> None:
    import zipfile

    ct_root = _parse(by_name["[Content_Types].xml"])
    has_ct = any(ov.get("PartName") == "/xl/metadata.xml" for ov in ct_root.findall(f"{{{ns_ct}}}Override"))
    if not has_ct:
        ov_el = ct_root.makeelement(
            f"{{{ns_ct}}}Override",
            {
                "PartName": "/xl/metadata.xml",
                "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
            },
        )
        ct_root.append(ov_el)
        by_name["[Content_Types].xml"] = _dump(ct_root)

    tmp_out = path + ".tmp"
    with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        written: set[str] = set()
        for info, _orig in entries:
            zout.writestr(info, by_name[info.filename])
            written.add(info.filename)
        if "xl/metadata.xml" not in written:
            zout.writestr("xl/metadata.xml", by_name["xl/metadata.xml"])
    os.replace(tmp_out, path)


def _inject_dynamic_array_metadata(path: str, da_cells: set[tuple[str, str]]) -> None:
    """Add Excel 365 dynamic-array `xl/metadata.xml` (`XLDAPR`) and `cm="1"` attributes on spilling cells (M-3)."""
    import zipfile
    from xml.etree import ElementTree as ET

    if not da_cells:
        return
    ns_s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"

    try:
        from lxml import etree as _ET

        def _parse(b: bytes):
            return _ET.fromstring(b)

        def _dump(el) -> bytes:
            return _ET.tostring(el, encoding="UTF-8", xml_declaration=True, standalone=True)
    except Exception:
        ET.register_namespace("", ns_s)

        def _parse(b: bytes):
            return ET.fromstring(b)

        def _dump(el) -> bytes:
            return ET.tostring(el, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(path, "r") as zin:
        entries = [(info, zin.read(info.filename)) for info in zin.infolist()]
    by_name = {info.filename: data for info, data in entries}

    wb_root = _parse(by_name["xl/workbook.xml"])
    rels_root = _parse(by_name["xl/_rels/workbook.xml.rels"])
    rid_to_target: dict[str, str] = {}
    used_rids: set[int] = set()
    has_meta_rel = False
    for rel in rels_root.findall(f"{{{ns_rel}}}Relationship"):
        rid = rel.get("Id") or ""
        if rid.startswith("rId") and rid[3:].isdigit():
            used_rids.add(int(rid[3:]))
        tgt = rel.get("Target") or ""
        if (rel.get("Type") or "").endswith("/sheetMetadata"):
            has_meta_rel = True
        rid_to_target[rid] = tgt.lstrip("/") if tgt.startswith("/") else f"xl/{tgt}"

    cells_by_part: dict[str, set[str]] = {}
    for sh in wb_root.findall(f".//{{{ns_s}}}sheet"):
        name = sh.get("name") or ""
        rid = sh.get(f"{{{ns_r}}}id") or ""
        part = rid_to_target.get(rid)
        if not part:
            continue
        coords = {coord for sname, coord in da_cells if sname == name}
        if coords:
            cells_by_part[part] = coords

    if not cells_by_part:
        return

    for part, coords in cells_by_part.items():
        if part not in by_name:
            continue
        s_root = _parse(by_name[part])
        changed = False
        for c_el in s_root.findall(f".//{{{ns_s}}}c"):
            if c_el.get("r") in coords:
                c_el.set("cm", "1")
                changed = True
        if changed:
            by_name[part] = _dump(s_root)

    by_name["xl/metadata.xml"] = _DA_METADATA_XML
    if not has_meta_rel:
        nxt = 1
        while nxt in used_rids:
            nxt += 1
        rel_el = rels_root.makeelement(
            f"{{{ns_rel}}}Relationship",
            {
                "Id": f"rId{nxt}",
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata",
                "Target": "metadata.xml",
            },
        )
        rels_root.append(rel_el)
        by_name["xl/_rels/workbook.xml.rels"] = _dump(rels_root)

    _add_metadata_content_type(path, ns_ct, entries, by_name, _parse, _dump)
