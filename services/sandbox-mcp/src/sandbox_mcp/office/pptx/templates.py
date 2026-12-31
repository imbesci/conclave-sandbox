from __future__ import annotations

import hashlib
import json

from sandbox_mcp.office.audit.output_checks import _resolve_ooxml_rel_target_candidates
from sandbox_mcp.office.sanitizing.relationships import (
    _owner_part_from_rels_path,
    _strip_dangling_rid_elements,
)
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import _NS_P, _NS_REL
from sandbox_mcp.office.zip_files.properties import _remove_content_type_override
from sandbox_mcp.pptx_builder.themes import DeckTheme as _PptxDeckTheme
from sandbox_mcp.pptx_templates.layouts import TemplateCatalog as _PptxTemplateCatalog
from sandbox_mcp.pptx_templates.package_paths import _rel_path_for as _pptx_rel_path_for


def _strip_pptx_template_metadata(parts: dict[str, bytes]) -> None:
    """Strip prior-client thumbnail, app.xml (TitlesOfParts/Company/Manager), core.xml, comment authors,
    comments, revision info, changesInfos, SharePoint customXml, and ppt/tags when creating a fresh
    deliverable from a corporate template (M2, N6)."""
    drop_parts = {
        p
        for p in parts
        if p
        in (
            "docProps/app.xml",
            "docProps/core.xml",
            "ppt/commentAuthors.xml",
            "ppt/authors.xml",
            "ppt/revisionInfo.xml",
        )
        or p.lower().startswith(
            (
                "docprops/thumbnail.",
                "ppt/comments/",
                "ppt/changesinfos/",
                "customxml/",
                "ppt/tags/",
            )
        )
    }
    if not drop_parts:
        return
    drop_lower = {p.lower() for p in drop_parts}
    for dp in drop_parts:
        parts.pop(dp, None)
        parts.pop(_pptx_rel_path_for(dp), None)
        if "[Content_Types].xml" in parts:
            parts["[Content_Types].xml"] = _remove_content_type_override(
                parts["[Content_Types].xml"], f"/{dp}"
            )
    for rpath in list(parts.keys()):
        if not rpath.endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            rroot = _parse_xml(parts[rpath])
        except Exception:
            continue
        bad_rids: set[str] = set()
        for rel in list(rroot.findall(f"{{{_NS_REL}}}Relationship")):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            cands = _resolve_ooxml_rel_target_candidates(owner, rel.get("Target") or "")
            if any(c.lower() in drop_lower for c in cands):
                rid_v = rel.get("Id")
                if rid_v:
                    bad_rids.add(rid_v)
                rroot.remove(rel)
        if bad_rids:
            parts[rpath] = _to_xml_bytes(rroot)
            if owner in parts and owner.lower().endswith(".xml"):
                cleaned = _strip_dangling_rid_elements(parts[owner], bad_rids)
                if cleaned is not None:
                    try:
                        croot = _parse_xml(cleaned)
                        for cdl in list(croot.findall(f".//{{{_NS_P}}}custDataLst")):
                            if len(cdl) == 0 and cdl.getparent() is not None:
                                cdl.getparent().remove(cdl)
                        cleaned = _to_xml_bytes(croot)
                    except Exception:
                        pass
                    parts[owner] = cleaned


def _pptx_theme_fingerprint(cat: _PptxTemplateCatalog) -> str:
    """Stable SHA-256 fingerprint of the actual `theme1.xml` colors & fonts written into the package (N4)."""
    payload = json.dumps(
        [sorted(cat.clr_scheme.items()), cat.major_font, cat.minor_font], separators=(",", ":")
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()[:24]


def _load_saved_pptx_theme(parts: dict[str, bytes], cat: _PptxTemplateCatalog) -> _PptxDeckTheme | None:
    """Reload persisted `ConclaveDeckTheme` from `docProps/custom.xml` if `theme1.xml` still matches the
    fingerprint recorded at creation time (N4)."""
    raw_custom = parts.get("docProps/custom.xml")
    if not raw_custom:
        return None
    try:
        root = _parse_xml(raw_custom)
        raw_json: str | None = None
        for prop in root:
            if prop.get("name") == "ConclaveDeckTheme" and len(prop) > 0 and prop[0].text:
                raw_json = prop[0].text
                break
        if not raw_json:
            return None
        parsed = json.loads(raw_json)
        if not isinstance(parsed, dict) or parsed.get("theme_sig") != _pptx_theme_fingerprint(cat):
            return None
        return _PptxDeckTheme.from_metadata_dict(parsed, slide_w=cat.slide_w, slide_h=cat.slide_h)
    except Exception:
        return None
