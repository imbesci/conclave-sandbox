from __future__ import annotations

import posixpath
import re

from lxml import etree as LET

from sandbox_mcp.office.audit.content_types import _resolve_ooxml_rel_target
from sandbox_mcp.office.pptx.base_parts import (
    _PPTX_NOTES_MASTER_RELS,
    _PPTX_NOTES_MASTER_XML,
    _PPTX_SLIDE_RELS,
)
from sandbox_mcp.office.pptx.slide_xml import _xml_esc_text
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import (
    _CT_NOTES_MASTER,
    _CT_NOTES_SLIDE,
    _NS_OREL,
    _NS_P,
    _NS_REL,
    _REL_NOTES_MASTER,
    _REL_NOTES_SLIDE,
    _REL_SLIDE,
)
from sandbox_mcp.office.zip_files.properties import _ensure_content_type_override, _ensure_relationship


def _pptx_notes_xml(notes_text: str) -> str:
    paras = "".join(
        f'<a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>{_xml_esc_text(line)}</a:t></a:r></a:p>'
        for line in (notes_text.splitlines() or [""])
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        f"<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody></p:sp>"
        "</p:spTree></p:cSld></p:notes>"
    )


def _ensure_pptx_notes_master(parts: dict[str, bytes]) -> str:
    """Ensure a valid `ppt/notesMasters/notesMaster1.xml` exists and is linked in `presentation.xml` (M3)."""
    nm_part = "ppt/notesMasters/notesMaster1.xml"
    if nm_part not in parts:
        parts[nm_part] = _PPTX_NOTES_MASTER_XML.encode()
        parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = _PPTX_NOTES_MASTER_RELS.encode()
        if "[Content_Types].xml" in parts:
            parts["[Content_Types].xml"] = _ensure_content_type_override(
                parts["[Content_Types].xml"], f"/{nm_part}", _CT_NOTES_MASTER
            )
    parts["ppt/_rels/presentation.xml.rels"], nm_rid = _ensure_relationship(
        parts["ppt/_rels/presentation.xml.rels"], _REL_NOTES_MASTER, "notesMasters/notesMaster1.xml"
    )
    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    if pres_root.find(f"{{{_NS_P}}}notesMasterIdLst") is None:
        nm_lst = LET.Element(f"{{{_NS_P}}}notesMasterIdLst")
        LET.SubElement(nm_lst, f"{{{_NS_P}}}notesMasterId", {f"{{{_NS_OREL}}}id": nm_rid})
        sld_master_lst = pres_root.find(f"{{{_NS_P}}}sldMasterIdLst")
        if sld_master_lst is not None:
            pres_root.insert(pres_root.index(sld_master_lst) + 1, nm_lst)
        else:
            pres_root.insert(0, nm_lst)
        parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
    return "../notesMasters/notesMaster1.xml"


def _write_notes_slide(parts: dict[str, bytes], slide_part: str, notes_text: str) -> str:
    """Create or update a slide's notesSlide without colliding with another slide's notes file (M3)."""
    nm_target = _ensure_pptx_notes_master(parts)
    s_base = posixpath.basename(slide_part)
    s_rels_path = f"ppt/slides/_rels/{s_base}.rels"
    s_rels_bytes = parts.get(s_rels_path, _PPTX_SLIDE_RELS.encode())
    s_rels_root = _parse_xml(s_rels_bytes)

    existing_notes: str | None = None
    for rel in s_rels_root.findall(f"{{{_NS_REL}}}Relationship"):
        if rel.get("Type") == _REL_NOTES_SLIDE and rel.get("Target"):
            existing_notes = _resolve_ooxml_rel_target(slide_part, rel.get("Target", ""))
            break

    if existing_notes:
        notes_part = existing_notes
    else:
        used_nums = [
            int(m.group(1)) for p in parts if (m := re.fullmatch(r"ppt/notesSlides/notesSlide(\d+)\.xml", p))
        ]
        next_n = (max(used_nums) + 1) if used_nums else 1
        notes_part = f"ppt/notesSlides/notesSlide{next_n}.xml"

    notes_base = posixpath.basename(notes_part)
    parts[notes_part] = _pptx_notes_xml(notes_text).encode()
    n_rels_root = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
    LET.SubElement(
        n_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": "rId1", "Type": _REL_SLIDE, "Target": f"../slides/{s_base}"},
    )
    LET.SubElement(
        n_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": "rId2", "Type": _REL_NOTES_MASTER, "Target": nm_target},
    )
    parts[f"ppt/notesSlides/_rels/{notes_base}.rels"] = _to_xml_bytes(n_rels_root)

    parts[s_rels_path], _ = _ensure_relationship(
        s_rels_bytes, _REL_NOTES_SLIDE, f"../notesSlides/{notes_base}"
    )
    parts["[Content_Types].xml"] = _ensure_content_type_override(
        parts["[Content_Types].xml"], f"/{notes_part}", _CT_NOTES_SLIDE
    )
    return notes_part
