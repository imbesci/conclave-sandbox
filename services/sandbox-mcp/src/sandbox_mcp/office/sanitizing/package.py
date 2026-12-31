from __future__ import annotations

import io
import posixpath
import zipfile
from typing import Literal

import extend_slides
from lxml import etree as LET

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import (
    _CT_CORE_PROPS,
    _CT_CUSTOM_PROPS,
    _NS_CT,
    _NS_REL,
    _NS_S,
    _REL_CORE_PROPS,
    _REL_CUSTOM_PROPS,
)
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _write_zip_parts
from sandbox_mcp.office.zip_files.properties import (
    _ensure_content_type_override,
    _ensure_relationship,
    _merge_core_props_xml,
    _merge_custom_props_xml,
)


def canonicalize_ooxml_zip(
    data: bytes,
    *,
    title: str | None = None,
    provenance: DeliverableProvenance | None = None,
    template: str = "office_document",
    processor: str = "extend-hq",
    ensure_calc_on_load: bool = False,
    preserve_from_original: bytes | None = None,
    strip_source_metadata: bool = False,
    extra_custom_props: dict[str, str] | None = None,
    remove_custom_props: set[str] | None = None,
) -> bytes:
    """Repackage an OOXML archive deterministically (fixed timestamps, sorted entries, merged Conclave + MIP
    provenance, proper lxml `calcPr` handling, and dangerous macro/OLE stripping)."""
    parts = _read_zip_parts(data)

    orig_custom: bytes | None = parts.get("docProps/custom.xml")
    orig_core: bytes | None = None if strip_source_metadata else parts.get("docProps/core.xml")
    if preserve_from_original and preserve_from_original[:4] == b"PK\x03\x04":
        orig_parts = _read_zip_parts(preserve_from_original)
        if orig_custom is None and "docProps/custom.xml" in orig_parts:
            orig_custom = orig_parts["docProps/custom.xml"]
        if not strip_source_metadata and orig_core is None and "docProps/core.xml" in orig_parts:
            orig_core = orig_parts["docProps/core.xml"]
        if not strip_source_metadata and "docProps/app.xml" not in parts and "docProps/app.xml" in orig_parts:
            parts["docProps/app.xml"] = orig_parts["docProps/app.xml"]
            if "[Content_Types].xml" in parts:
                parts["[Content_Types].xml"] = _ensure_content_type_override(
                    parts["[Content_Types].xml"],
                    "/docProps/app.xml",
                    "application/vnd.openxmlformats-officedocument.extended-properties+xml",
                )
        orig_ct_map: dict[str, str] = {}
        if "[Content_Types].xml" in orig_parts:
            for ov in _parse_xml(orig_parts["[Content_Types].xml"]).findall(f"{{{_NS_CT}}}Override"):
                pn, ct = ov.get("PartName"), ov.get("ContentType")
                if pn and ct:
                    orig_ct_map[pn] = ct
        for op_name, op_bytes in orig_parts.items():
            if op_name.startswith("docMetadata/") and op_name not in parts:
                parts[op_name] = op_bytes
                if "[Content_Types].xml" in parts:
                    ct_val = orig_ct_map.get(f"/{op_name}", "application/xml")
                    parts["[Content_Types].xml"] = _ensure_content_type_override(
                        parts["[Content_Types].xml"], f"/{op_name}", ct_val
                    )
        if "_rels/.rels" in orig_parts and "_rels/.rels" in parts:
            for rel in _parse_xml(orig_parts["_rels/.rels"]).findall(f"{{{_NS_REL}}}Relationship"):
                tgt = rel.get("Target", "")
                rtype = rel.get("Type", "")
                if (
                    tgt.startswith("docMetadata/")
                    or "classificationlabels" in rtype.lower()
                    or (not strip_source_metadata and "extended-properties" in rtype.lower())
                ) and tgt in parts:
                    parts["_rels/.rels"], _ = _ensure_relationship(parts["_rels/.rels"], rtype, tgt)

    _sanitize_ooxml_parts(parts)

    if provenance is not None:
        parts["docProps/core.xml"] = _merge_core_props_xml(
            orig_core, title, provenance.watermark, ", ".join(provenance.sources), provenance.generated_at
        )
        parts["docProps/custom.xml"] = _merge_custom_props_xml(
            orig_custom,
            provenance,
            template,
            processor=processor,
            preserve_mip_only=strip_source_metadata,
            extra_props=extra_custom_props,
            remove_props=remove_custom_props,
        )
        if "[Content_Types].xml" in parts:
            ct = _ensure_content_type_override(
                parts["[Content_Types].xml"], "/docProps/core.xml", _CT_CORE_PROPS
            )
            ct = _ensure_content_type_override(ct, "/docProps/custom.xml", _CT_CUSTOM_PROPS)
            parts["[Content_Types].xml"] = ct
        if "_rels/.rels" in parts:
            rels, _ = _ensure_relationship(parts["_rels/.rels"], _REL_CORE_PROPS, "docProps/core.xml")
            rels, _ = _ensure_relationship(rels, _REL_CUSTOM_PROPS, "docProps/custom.xml")
            parts["_rels/.rels"] = rels

    if ensure_calc_on_load and "xl/workbook.xml" in parts:
        wb_root = _parse_xml(parts["xl/workbook.xml"])
        calc_pr = wb_root.find(f"{{{_NS_S}}}calcPr")
        if calc_pr is not None:
            calc_pr.set("fullCalcOnLoad", "1")
        else:
            calc_pr = LET.Element(f"{{{_NS_S}}}calcPr", {"calcId": "191029", "fullCalcOnLoad": "1"})
            ext_lst = wb_root.find(f"{{{_NS_S}}}extLst")
            if ext_lst is not None:
                wb_root.insert(wb_root.index(ext_lst), calc_pr)
            else:
                wb_root.append(calc_pr)
        parts["xl/workbook.xml"] = _to_xml_bytes(wb_root)

    return _write_zip_parts(parts)


def detect_office_family(data: bytes, filename: str | None = None) -> Literal["word", "excel", "powerpoint"]:
    """Detect whether an Office file belongs to Word, Excel, or PowerPoint."""
    validate_office_input_bounds(data)
    ext = posixpath.splitext((filename or "").lower())[1]
    if ext in (".docx", ".docm", ".doc", ".odt", ".fodt", ".dotx", ".dotm"):
        return "word"
    if ext in (".xlsx", ".xlsm", ".xlsb", ".xls", ".csv", ".xltx", ".xltm"):
        return "excel"
    if ext in (".pptx", ".pptm", ".ppt", ".odp", ".odg", ".potx", ".potm"):
        return "powerpoint"

    if data[:4] == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                names = set(zf.namelist())
            if "word/document.xml" in names:
                return "word"
            if "xl/workbook.xml" in names:
                return "excel"
            if "ppt/presentation.xml" in names:
                return "powerpoint"
        except zipfile.BadZipFile:
            pass
    try:
        fmt = extend_slides.detect_format(data)
        if fmt in ("pptx", "ppt", "odp", "odg"):
            return "powerpoint"
    except Exception:
        pass
    raise ValueError("unrecognized Office file format")
