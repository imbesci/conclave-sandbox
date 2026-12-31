"""What the parts of an Office package declare about each other: content types and relationships."""

from __future__ import annotations

import posixpath
import zipfile
from dataclasses import dataclass, field
from typing import Any
from urllib.parse import unquote

from sandbox_mcp.office.audit.content_types import (
    _SPREADSHEET_REL_SUFFIXES,
    _iter_rels_stream,
    _resolve_ooxml_rel_target,
)
from sandbox_mcp.office.audit.dangerous_parts import _read_content_types
from sandbox_mcp.office.audit.limits import _MAX_AUDIT_RELS, _MAX_METADATA_PART_BYTES
from sandbox_mcp.office.audit.package_scan import PackageScan
from sandbox_mcp.office.audit.part_audit import FormulaFindings
from sandbox_mcp.office.sanitizing.relationships import _owner_part_from_rels_path


def _no_content_types() -> dict[str, Any]:
    return {
        "xml_parts": set(),
        "xml_exts": set(),
        "non_xml_parts": set(),
        "non_xml_exts": set(),
        "ct_by_part": {},
        "ct_by_ext": {},
        "bad_cts": [],
        "has_binary_workbook": False,
    }


@dataclass
class PackageLinks:
    ct_info: dict[str, Any] = field(default_factory=_no_content_types)
    rels_records: list[tuple[str, str | None, str, str, str, str]] = field(default_factory=list)
    chart_pkg_targets: set[str] = field(default_factory=set)
    non_chart_emb_targets: set[str] = field(default_factory=set)
    spreadsheet_rel_targets: set[str] = field(default_factory=set)
    non_image_rel_targets: set[str] = field(default_factory=set)
    has_binary_workbook: bool = False
    allowed_chart_xlsx: set[str] = field(default_factory=set)
    declared_xml: set[str] = field(default_factory=set)
    non_image_rel_matched: set[str] = field(default_factory=set)

    def read_content_types(self, scan: PackageScan, findings: FormulaFindings) -> str | None:
        if "[content_types].xml" in scan.info_by_low:
            try:
                self.ct_info = _read_content_types(
                    scan.limits.max_entry_bytes,
                    scan.limits.deadline,
                    scan.limits.cancel_event,
                    scan.zf,
                    scan.info_by_low,
                    findings.seen_ns_prefixes,
                    findings.seen_ns_uris,
                )
            except TimeoutError:
                raise
            except Exception as exc:
                return f"Office export blocked: malformed OOXML package ({exc})"
            if self.ct_info["bad_cts"]:
                return (
                    "Office export blocked: disallowed active content or external relationships "
                    f"({', '.join(self.ct_info['bad_cts'][:4])})"
                )
        self.has_binary_workbook = "xl/workbook.bin" in scan.info_by_low or bool(
            self.ct_info["has_binary_workbook"]
        )
        return None

    def read_relationships(self, scan: PackageScan, findings: FormulaFindings) -> str | None:
        for low, info in scan.info_by_low.items():
            if not low.endswith(".rels"):
                continue
            try:
                error = self._read_rels_part(scan, findings, low, info)
            except TimeoutError:
                raise
            except Exception as exc:
                return f"Office export blocked: malformed OOXML package ({exc})"
            if error is not None:
                return error
        self.allowed_chart_xlsx = self.chart_pkg_targets - self.non_chart_emb_targets
        return None

    def _read_rels_part(
        self, scan: PackageScan, findings: FormulaFindings, low: str, info: zipfile.ZipInfo
    ) -> str | None:
        limits = scan.limits
        owner = _owner_part_from_rels_path(info.filename)
        with scan.zf.open(info, "r") as rf:
            for rid, rtype, target, tmode in _iter_rels_stream(
                limits.stream(rf, max_entry_bytes=min(limits.max_entry_bytes, _MAX_METADATA_PART_BYTES)),
                deadline=limits.deadline,
                cancel_event=limits.cancel_event,
                seen_ns_prefixes=findings.seen_ns_prefixes,
                seen_ns_uris=findings.seen_ns_uris,
            ):
                if len(self.rels_records) >= _MAX_AUDIT_RELS:
                    return "Office export blocked: malformed OOXML package (excessive relationships)"
                self.rels_records.append((info.filename, owner, rid, rtype, target, tmode))
                if tmode == "external":
                    continue
                res = _resolve_ooxml_rel_target(owner, target)
                if not res:
                    continue
                rsuffix = rtype.lower().rsplit("/", 1)[-1]
                self._note_embedding(scan, low, res.lower(), rsuffix)
                self._note_target(res.lower(), rsuffix)
        return None

    def _note_embedding(self, scan: PackageScan, rels_low: str, res_low: str, rsuffix: str) -> None:
        """Only the workbook behind a native PowerPoint or Word chart may be embedded."""
        is_chart = any(
            main in scan.info_by_low
            and rels_low.startswith(f"{app}/charts/_rels/")
            and rsuffix == "package"
            and res_low.startswith(f"{app}/embeddings/")
            and res_low.endswith(".xlsx")
            for app, main in (("ppt", "ppt/presentation.xml"), ("word", "word/document.xml"))
        )
        if is_chart:
            self.chart_pkg_targets.add(res_low)
        elif "/embeddings/" in res_low or res_low.startswith(("ppt/embeddings/", "word/embeddings/")):
            self.non_chart_emb_targets.add(res_low)

    def _note_target(self, res_low: str, rsuffix: str) -> None:
        if rsuffix in _SPREADSHEET_REL_SUFFIXES:
            self.spreadsheet_rel_targets.add(res_low)
        if rsuffix != "image":
            self.non_image_rel_targets.add(res_low)
        if rsuffix in ("officedocument", "workbook"):
            ct_info = self.ct_info
            tgt_ext = posixpath.splitext(res_low)[1].lstrip(".").lower()
            is_non_xml_wb = (
                tgt_ext == "bin"
                or res_low in ct_info["non_xml_parts"]
                or (tgt_ext in ct_info["non_xml_exts"] and res_low not in ct_info["xml_parts"])
            )
            if is_non_xml_wb:
                self.has_binary_workbook = True

    def match_targets(self, scan: PackageScan) -> str | None:
        """Find the entries that are declared as XML, or that a relationship points to, under any spelling."""
        info_by_low, ct_info = scan.info_by_low, self.ct_info
        unquoted_to_lows: dict[str, list[str]] = {}
        for low in info_by_low:
            unquoted_to_lows.setdefault(unquote(low), []).append(low)
        for ct_p in ct_info["xml_parts"]:
            self.declared_xml.add(ct_p)
            self.declared_xml.update(unquoted_to_lows.get(ct_p, ()))
        for low in info_by_low:
            ext = posixpath.splitext(low)[1].lstrip(".").lower()
            if ext and ext in ct_info["xml_exts"] and low not in ct_info["non_xml_parts"]:
                self.declared_xml.add(low)
        for res_low in self.spreadsheet_rel_targets:
            matched_lows = [res_low] if res_low in info_by_low else unquoted_to_lows.get(res_low, [])
            if not matched_lows:
                return (
                    f"Office export blocked: worksheet relationship target missing from archive ({res_low})"
                )
            self.declared_xml.update(matched_lows)
            self.non_image_rel_matched.update(matched_lows)
        for res_low in self.non_image_rel_targets:
            matched_lows = [res_low] if res_low in info_by_low else unquoted_to_lows.get(res_low, [])
            self.non_image_rel_matched.update(matched_lows)
        return None
