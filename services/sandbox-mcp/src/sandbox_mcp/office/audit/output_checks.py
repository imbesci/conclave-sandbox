from __future__ import annotations

import posixpath
import zipfile

from sandbox_mcp.office.audit.xlsx_parts import _audit_xlsx_xml_formulas
from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.parts import _sanitize_ooxml_parts
from sandbox_mcp.office.sanitizing.relationships import _owner_part_from_rels_path
from sandbox_mcp.office.xml_basics import _parse_xml
from sandbox_mcp.office.xml_names import _NS_OREL, _NS_P, _NS_REL
from sandbox_mcp.office.zip_files.parts import _read_zip_parts, _read_zip_parts_with_meta
from sandbox_mcp.office.zip_files.properties import _extract_file_custom_properties


def _resolve_ooxml_rel_target_candidates(owner_part: str | None, raw_target: str) -> list[str]:
    """Resolve an OPC relationship target to both raw (preserving literal `%20` filenames) and URL-decoded
    normalized package paths (N1)."""
    from urllib.parse import unquote

    base_raw = raw_target.split("#", 1)[0].strip().replace("\\", "/")
    if not base_raw or "://" in base_raw or base_raw.startswith("mailto:"):
        return []
    out: list[str] = []
    for cand in (base_raw, unquote(base_raw)):
        if not cand or "://" in cand or cand.startswith("mailto:"):
            continue
        if cand.startswith("/"):
            norm = posixpath.normpath(cand.lstrip("/"))
        else:
            base = posixpath.dirname(owner_part) if owner_part else ""
            norm = posixpath.normpath(posixpath.join(base, cand))
        if norm and not norm.startswith("..") and norm != "." and norm not in out:
            out.append(norm)
    return out


def _dangling_internal_rels(parts: dict[str, bytes]) -> set[tuple[str, str]]:
    """Return `(rpath_lower, raw_target_lower)` for internal `.rels` entries whose target does not exist in `parts`
    (case-insensitive per OPC, checking both literal and percent-decoded paths, N1)."""
    parts_lower = {k.lower() for k in parts}
    dangling: set[tuple[str, str]] = set()
    for rpath, rbytes in parts.items():
        if not rpath.endswith(".rels"):
            continue
        owner = _owner_part_from_rels_path(rpath) or "_"
        try:
            rroot = _parse_xml(rbytes)
        except Exception as exc:
            raise ValueError(f"Office output has unreadable relationship part: {rpath}") from exc
        for rel in rroot.findall(f"{{{_NS_REL}}}Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            raw_tgt = (rel.get("Target") or "").strip()
            if not raw_tgt or raw_tgt.startswith("#"):
                continue
            tgt_no_frag = raw_tgt.split("#", 1)[0]
            if not tgt_no_frag:
                continue
            cands = _resolve_ooxml_rel_target_candidates(owner, tgt_no_frag)
            if not cands or not any(c.lower() in parts_lower for c in cands):
                dangling.add((rpath.lower(), raw_tgt.lower()))
    return dangling


def _dangling_pres_refs(parts: dict[str, bytes]) -> set[tuple[str, str]]:
    """Return `(tag_name, rid)` for `ppt/presentation.xml` slide/master/custom-show refs missing from `.rels`."""
    if "ppt/presentation.xml" not in parts or "ppt/_rels/presentation.xml.rels" not in parts:
        return set()
    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    pres_rids = {
        rel.get("Id", "")
        for rel in _parse_xml(parts["ppt/_rels/presentation.xml.rels"]).findall(f"{{{_NS_REL}}}Relationship")
        if rel.get("Id")
    }
    bad: set[tuple[str, str]] = set()
    for ref_tag in ("sldId", "sldMasterId", "notesMasterId", "handoutMasterId"):
        for el in pres_root.findall(f".//{{{_NS_P}}}{ref_tag}"):
            rid = el.get(f"{{{_NS_OREL}}}id", "")
            if rid and rid not in pres_rids:
                bad.add((ref_tag, rid))
    for el in pres_root.findall(f".//{{{_NS_P}}}custShowLst//{{{_NS_P}}}sld"):
        rid = el.get(f"{{{_NS_OREL}}}id", "")
        if rid and rid not in pres_rids:
            bad.add(("custShow", rid))
    return bad


def verify_office_output_invariants(
    out_bytes: bytes,
    *,
    original_bytes: bytes | None = None,
    fmt: str | None = None,
    expected_provenance: DeliverableProvenance | None = None,
    return_parts: bool = False,
) -> tuple[dict[str, bytes], list[zipfile.ZipInfo], bytes] | None:
    """Comprehensive pure-XML post-verification run inside `sandbox-mcp` on executor-produced OOXML outputs
    (defense-in-depth for H1/N9/Issue 2/B1/B2):
    - Enforces archive bounds, strict ZIP layout, and verified DEFLATE/CRC bounds in ONE single ZipFile pass
    - Re-runs `_sanitize_ooxml_parts` on a copy and REJECTS if any dangerous part, relationship, macro sheet,
      connection, queryTable, customUI, altChunk, external media/template, unsafe hyperlink, or Word DDE/INCLUDE
      field exists (part-name-agnostic & Transitional/Strict namespace-agnostic)
    - Audits EVERY SpreadsheetML/Excel-extension formula across ALL `*.xml` parts regardless of folder names
    - Verifies `docProps/custom.xml` Conclave provenance matches `expected_provenance`
    - Verifies Purview/MIP `docMetadata/*` and `MSIP_Label_*` properties survived mutation.

    When ``return_parts=True``, returns ``(parts, infos, archive_comment)`` so the caller's DLP scan can inspect
    the exact same verified entry bytes, comments, and extra fields without opening or decompressing the ZIP again.
    """
    if not out_bytes:
        raise ValueError("empty Office file")
    if len(out_bytes) > MAX_OFFICE_INPUT_BYTES:
        raise ValueError(f"Office file exceeds maximum input size ({MAX_OFFICE_INPUT_BYTES} bytes)")
    if out_bytes[:4] != b"PK\x03\x04":
        raise ValueError("Office output is not a valid OOXML package")
    parts, infos, archive_comment = _read_zip_parts_with_meta(out_bytes)

    removed = _sanitize_ooxml_parts(dict(parts))
    if removed:
        raise ValueError("Office output contains disallowed active content or relationships")

    if _audit_xlsx_xml_formulas(parts):
        raise ValueError("workbook contains disallowed formulas")

    out_props: dict[str, str] | None = None
    if expected_provenance is not None:
        out_props = _extract_file_custom_properties(parts=parts)
        expected_map = {
            "ConclaveSpaceId": expected_provenance.space_id,
            "ConclaveEpoch": str(expected_provenance.epoch),
            "ConclaveTaskId": expected_provenance.task_id,
            "ConclaveRootTaskId": expected_provenance.root_task_id,
            "ConclaveWatermark": expected_provenance.watermark,
        }
        for k, exp_v in expected_map.items():
            if out_props.get(k) != exp_v:
                raise ValueError("Office output provenance mismatch")

    orig_parts: dict[str, bytes] | None = None
    if original_bytes and original_bytes[:4] == b"PK\x03\x04":
        orig_parts = _read_zip_parts(original_bytes)
        for op_name in orig_parts:
            if op_name.startswith("docMetadata/") and op_name not in parts:
                raise ValueError("Office output stripped sensitivity label metadata")
        orig_props = _extract_file_custom_properties(parts=orig_parts)
        if out_props is None:
            out_props = _extract_file_custom_properties(parts=parts)
        for pk, pv in orig_props.items():
            if pk.startswith("MSIP_Label_") and out_props.get(pk) != pv:
                raise ValueError("Office output stripped sensitivity label metadata")

    orig_dangling = _dangling_internal_rels(orig_parts) if orig_parts is not None else set()
    new_dangling = _dangling_internal_rels(parts) - orig_dangling
    if new_dangling:
        rpath_bad, tgt_bad = min(new_dangling)
        raise ValueError(f"Office output contains dangling relationship: {rpath_bad} -> {tgt_bad}")

    orig_pres_bad = _dangling_pres_refs(orig_parts) if orig_parts is not None else set()
    new_pres_bad = _dangling_pres_refs(parts) - orig_pres_bad
    if new_pres_bad:
        ref_tag, rid = min(new_pres_bad)
        raise ValueError(f"Office output presentation.xml has dangling {ref_tag} reference: {rid}")

    orig_struct_bad = _pptx_slide_structural_defects(orig_parts) if orig_parts is not None else set()
    new_struct_bad = _pptx_slide_structural_defects(parts) - orig_struct_bad
    if new_struct_bad:
        sp, reason = min(new_struct_bad)
        raise ValueError(f"Office output slide {sp} failed OOXML structural check: {reason}")

    return (parts, infos, archive_comment) if return_parts else None


def _pptx_slide_structural_defects(parts: dict[str, bytes]) -> set[tuple[str, str]]:
    """Detect schema/markup-compatibility defects in PowerPoint slide parts (M5)."""
    defects: set[tuple[str, str]] = set()
    r_id_attr = f"{{{_NS_OREL}}}id"
    r_embed_attr = f"{{{_NS_OREL}}}embed"
    for pname, raw in parts.items():
        if not (pname.startswith("ppt/slides/slide") and pname.endswith(".xml")):
            continue
        try:
            root = _parse_xml(raw)
        except Exception:
            defects.add((pname, "unparseable slide XML"))
            continue
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            local = el.tag.rsplit("}", 1)[-1]
            if local == "custDataLst" and len(el) == 0:
                defects.add((pname, "empty custDataLst element"))
            elif local == "tags" and not (el.get(r_id_attr) or "").strip():
                defects.add((pname, "tags element missing r:id"))
            elif local == "imgLayer" and not (el.get(r_embed_attr) or "").strip():
                defects.add((pname, "imgLayer element missing r:embed"))
            elif local == "chart" and "chart" in el.tag.lower() and not (el.get(r_id_attr) or "").strip():
                defects.add((pname, "chart reference missing r:id"))
            elif local == "Choice" and "markup-compatibility" in el.tag.lower():
                req = (el.get("Requires") or "").strip()
                if req:
                    declared = set(el.nsmap.keys())
                    for pref in req.split():
                        if pref not in declared:
                            defects.add((pname, f"mc:Choice requires undeclared prefix {pref!r}"))
    return defects
