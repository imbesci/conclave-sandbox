from __future__ import annotations

import posixpath

from sandbox_mcp.office.sanitizing.dangerous_fields import _neutralize_dangerous_word_fields
from sandbox_mcp.office.sanitizing.relationships import (
    _owner_part_from_rels_path,
    _strip_dangling_rid_elements,
)
from sandbox_mcp.office.sanitizing.word_fields import _is_safe_external_hyperlink
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes
from sandbox_mcp.office.xml_names import (
    _CT_PPTX_MAIN,
    _CT_WORD_MAIN,
    _DANGEROUS_REL_SUFFIXES,
    _NS_CT,
    _NS_REL,
)
from sandbox_mcp.office.zip_files.properties import _remove_content_type_override


def _remove_dangerous_parts(
    parts: dict[str, bytes], allow_chart_xlsx_embeddings: bool, removed: list[str], _resolve_rel_target
) -> set[str]:
    allowed_chart_xlsx: set[str] = set()
    has_ppt_main = any(k.lower() == "ppt/presentation.xml" for k in parts)
    has_word_main = any(k.lower() == "word/document.xml" for k in parts)
    if allow_chart_xlsx_embeddings and (has_ppt_main or has_word_main):
        chart_pkg_targets: set[str] = set()
        non_chart_emb_targets: set[str] = set()
        for rpath, rraw in parts.items():
            rlow_p = rpath.lower()
            if not rlow_p.endswith(".rels"):
                continue
            owner = _owner_part_from_rels_path(rpath)
            try:
                r_root = _parse_xml(rraw)
            except Exception:
                continue
            for rel in r_root.findall(f"{{{_NS_REL}}}Relationship"):
                if (rel.get("TargetMode") or "").lower() == "external":
                    continue
                tgt = (rel.get("Target") or "").strip()
                res = _resolve_rel_target(owner, tgt)
                if not res:
                    continue
                res_low = res.lower()
                rsuffix = (rel.get("Type") or "").lower().rsplit("/", 1)[-1]
                is_ppt_chart = (
                    has_ppt_main
                    and rlow_p.startswith("ppt/charts/_rels/")
                    and rsuffix == "package"
                    and res_low.startswith("ppt/embeddings/")
                    and res_low.endswith(".xlsx")
                )
                is_word_chart = (
                    has_word_main
                    and rlow_p.startswith("word/charts/_rels/")
                    and rsuffix == "package"
                    and res_low.startswith("word/embeddings/")
                    and res_low.endswith(".xlsx")
                )
                if is_ppt_chart or is_word_chart:
                    chart_pkg_targets.add(res_low)
                elif "/embeddings/" in res_low or res_low.startswith(("ppt/embeddings/", "word/embeddings/")):
                    non_chart_emb_targets.add(res_low)
        allowed_chart_xlsx = chart_pkg_targets - non_chart_emb_targets

    dangerous_part_prefixes = (
        "word/activeX/",
        "ppt/activeX/",
        "xl/activeX/",
        "word/embeddings/",
        "ppt/embeddings/",
        "xl/embeddings/",
        "xl/externalLinks/",
        "xl/macrosheets/",
        "xl/dialogsheets/",
        "xl/queryTables/",
        "customUI/",
    )
    dangerous_exact = {
        "word/vbaProject.bin",
        "word/vbaData.xml",
        "ppt/vbaProject.bin",
        "xl/vbaProject.bin",
        "xl/connections.xml",
    }
    for pname in list(parts.keys()):
        low = pname.lower()
        if low in allowed_chart_xlsx:
            continue
        if (
            pname in dangerous_exact
            or (low.endswith(".bin") and "vba" in low)
            or any(pname.startswith(p) for p in dangerous_part_prefixes)
            or any(
                seg in low
                for seg in (
                    "/activex/",
                    "/embeddings/",
                    "/externallinks/",
                    "/macrosheets/",
                    "/dialogsheets/",
                    "/querytables/",
                    "/customui/",
                    "afchunk",
                )
            )
        ):
            parts.pop(pname, None)
            removed.append(pname)
            if "[Content_Types].xml" in parts:
                parts["[Content_Types].xml"] = _remove_content_type_override(
                    parts["[Content_Types].xml"], f"/{pname}"
                )
    return allowed_chart_xlsx


def _strip_dangerous_rels(
    parts: dict[str, bytes],
    removed: list[str],
    allowed_chart_xlsx: set[str],
    _resolve_rel_target,
    removed_rids_by_owner: dict[str, set[str]],
    stripped_rel_targets: set[str],
    remaining_rel_targets: set[str],
) -> None:
    for rpath in list(parts.keys()):
        if not rpath.lower().endswith(".rels"):
            continue
        try:
            r_root = _parse_xml(parts[rpath])
        except Exception:
            continue
        changed = False
        owner = _owner_part_from_rels_path(rpath)
        for rel in list(r_root.findall(f"{{{_NS_REL}}}Relationship")):
            rtype = rel.get("Type", "")
            rlow = rtype.lower()
            rsuffix = rlow.rsplit("/", 1)[-1]
            tmode = (rel.get("TargetMode") or "").lower()
            target = (rel.get("Target") or "").strip()
            tlow = target.lower()
            resolved_target = _resolve_rel_target(owner, target) if tmode != "external" else None
            if (
                resolved_target
                and resolved_target.lower() in allowed_chart_xlsx
                and rsuffix == "package"
                and (
                    (
                        rpath.lower().startswith("ppt/charts/_rels/")
                        and resolved_target.lower().startswith("ppt/embeddings/")
                    )
                    or (
                        rpath.lower().startswith("word/charts/_rels/")
                        and resolved_target.lower().startswith("word/embeddings/")
                    )
                )
            ):
                remaining_rel_targets.add(resolved_target)
                continue
            bad_external_hyperlink = (
                tmode == "external" and rsuffix == "hyperlink" and not _is_safe_external_hyperlink(target)
            )
            if (
                rsuffix in _DANGEROUS_REL_SUFFIXES
                or "vbaproject" in rlow
                or "activex" in rlow
                or "macrosheet" in rlow
                or "dialogsheet" in rlow
                or "ui/extensibility" in rlow
                or "customui" in rlow
                or (tmode == "external" and rsuffix != "hyperlink")
                or bad_external_hyperlink
                or any(
                    seg in tlow
                    for seg in (
                        "vbaproject.bin",
                        "activex/",
                        "embeddings/",
                        "externallinks/",
                        "macrosheets/",
                        "dialogsheets/",
                        "connections.xml",
                        "querytables/",
                        "customui/",
                        "afchunk",
                    )
                )
            ):
                rid = rel.get("Id", "")
                r_root.remove(rel)
                removed.append(f"{rpath}:{rid}")
                if owner and rid:
                    removed_rids_by_owner.setdefault(owner, set()).add(rid)
                if resolved_target:
                    stripped_rel_targets.add(resolved_target)
                changed = True
            elif resolved_target:
                remaining_rel_targets.add(resolved_target)
        if changed:
            parts[rpath] = _to_xml_bytes(r_root)


def _remove_dangerous_relationships(
    parts: dict[str, bytes], removed: list[str], allowed_chart_xlsx: set[str], _resolve_rel_target
) -> None:
    removed_rids_by_owner: dict[str, set[str]] = {}
    stripped_rel_targets: set[str] = set()
    remaining_rel_targets: set[str] = set()
    _strip_dangerous_rels(
        parts,
        removed,
        allowed_chart_xlsx,
        _resolve_rel_target,
        removed_rids_by_owner,
        stripped_rel_targets,
        remaining_rel_targets,
    )

    for orphan in sorted(stripped_rel_targets - remaining_rel_targets):
        if (
            orphan in parts
            and orphan != "[Content_Types].xml"
            and not orphan.startswith(("docProps/", "docMetadata/", "_rels/"))
            and orphan not in ("word/document.xml", "xl/workbook.xml", "ppt/presentation.xml")
        ):
            parts.pop(orphan, None)
            removed.append(orphan)
            if "[Content_Types].xml" in parts:
                parts["[Content_Types].xml"] = _remove_content_type_override(
                    parts["[Content_Types].xml"], f"/{orphan}"
                )

    for owner_part, bad_rids in removed_rids_by_owner.items():
        if owner_part in parts and owner_part.lower().endswith(".xml"):
            cleaned_xml = _strip_dangling_rid_elements(parts[owner_part], bad_rids)
            if cleaned_xml is not None:
                parts[owner_part] = cleaned_xml


def _sanitize_ooxml_parts(parts: dict[str, bytes], *, allow_chart_xlsx_embeddings: bool = False) -> list[str]:
    """Strip VBA macros, Excel 4.0 macrosheets/dialogsheets, external connections/queryTables, customUI,
    altChunk (`aFChunk`), ActiveX controls, unsafe OLE/external-template/external-media/non-HTTP-hyperlink
    relationships, dangling r:id elements, and DDE/INCLUDE Word fields across ALL XML parts regardless of
    folder names or Transitional/Strict namespaces (M6, N5, Issue 2, B1, B2).

    When ``allow_chart_xlsx_embeddings`` is True on a PowerPoint deck, native chart backing workbooks
    (``ppt/embeddings/*.xlsx`` referenced solely by ``ppt/charts/_rels/*.rels`` ``package`` relationships,
    never ``oleObject``) are kept so callers can recursively sanitize and formula-audit them (M-6).
    """
    from urllib.parse import unquote

    removed: list[str] = []

    def _resolve_rel_target(owner_part: str | None, raw_target: str) -> str | None:
        tgt = unquote(raw_target.split("#", 1)[0].strip())
        if not tgt or "://" in tgt or tgt.startswith("mailto:"):
            return None
        if tgt.startswith("/"):
            return posixpath.normpath(tgt.lstrip("/"))
        base = posixpath.dirname(owner_part) if owner_part else ""
        return posixpath.normpath(posixpath.join(base, tgt))

    allowed_chart_xlsx = _remove_dangerous_parts(
        parts, allow_chart_xlsx_embeddings, removed, _resolve_rel_target
    )

    _remove_dangerous_relationships(parts, removed, allowed_chart_xlsx, _resolve_rel_target)

    for pname in list(parts.keys()):
        if not pname.lower().endswith(".xml") or pname.lower() == "[content_types].xml":
            continue
        cleaned_w, cnt = _neutralize_dangerous_word_fields(parts[pname])
        if cleaned_w is not None and cnt:
            parts[pname] = cleaned_w
            removed.append(f"{pname}:fields({cnt})")

    if "[Content_Types].xml" in parts:
        ct_root = _parse_xml(parts["[Content_Types].xml"])
        ct_changed = False
        for ov in list(ct_root.findall(f"{{{_NS_CT}}}Override")):
            ct = ov.get("ContentType", "")
            ct_low = ct.lower()
            if "word.document.macroenabled" in ct_low or "word.template.macroenabled" in ct_low:
                ov.set("ContentType", _CT_WORD_MAIN)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif (
                "powerpoint.presentation.macroenabled" in ct_low
                or "powerpoint.template.macroenabled" in ct_low
                or "powerpoint.slideshow.macroenabled" in ct_low
            ):
                ov.set("ContentType", _CT_PPTX_MAIN)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif "excel.sheet.macroenabled" in ct_low or "excel.template.macroenabled" in ct_low:
                ov.set(
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                )
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
            elif any(
                bad_ct in ct_low
                for bad_ct in (
                    "macrosheet",
                    "dialogsheet",
                    "vbaproject",
                    "activex",
                    "connections+xml",
                    "querytable+xml",
                )
            ):
                ct_root.remove(ov)
                ct_changed = True
                removed.append(f"ct:{ov.get('PartName', '')}")
        if ct_changed:
            parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)
    return removed
