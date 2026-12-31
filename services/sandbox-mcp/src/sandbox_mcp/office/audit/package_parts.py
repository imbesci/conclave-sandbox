"""Reads every part of an Office package: XML through the formula audit, nested archives through their own audit."""

from __future__ import annotations

import posixpath
import zipfile
from dataclasses import dataclass
from urllib.parse import unquote

from sandbox_mcp.office.audit.nested_archives import (
    _NESTED_ARCHIVE_EXTS,
    _NESTED_OOXML_EXTS,
    _looks_like_nested_archive,
    _may_hold_nested_zip,
)
from sandbox_mcp.office.audit.package_links import PackageLinks
from sandbox_mcp.office.audit.package_scan import PackageScan
from sandbox_mcp.office.audit.part_audit import FormulaFindings
from sandbox_mcp.office.audit.streams import _BoundedZipStream, _check_audit_abort, _looks_like_xml_bytes
from sandbox_mcp.office.audit.violations import _FirstViolationError
from sandbox_mcp.office.audit.xml_parts import _stream_audit_xml_part
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer


@dataclass(frozen=True)
class _PartKind:
    nested_expect: bool
    is_known_nested: bool
    is_svg_media: bool
    must_be_xml: bool


def audit_package_parts(scan: PackageScan, links: PackageLinks, findings: FormulaFindings) -> str | None:
    """Audit the workbook first and the worksheets last, so that names are known before formulas use them."""
    budget = [scan.limits.max_total_bytes]
    ordered_infos = sorted(
        scan.infos,
        key=lambda i: (
            0 if "workbook" in i.filename.lower() else (1 if "worksheet" not in i.filename.lower() else 2),
            i.filename,
        ),
    )
    for info in ordered_infos:
        _check_audit_abort(scan.limits.deadline, scan.limits.cancel_event)
        if info.is_dir() or info.filename.lower() == "[content_types].xml":
            continue
        try:
            error = _audit_part(scan, links, findings, budget, info)
        except _FirstViolationError:
            break
        if error:
            return error
    return None


def _part_kind(scan: PackageScan, links: PackageLinks, info: zipfile.ZipInfo) -> _PartKind:
    plow = info.filename.lower()
    ct_info = links.ct_info
    ext = posixpath.splitext(info.filename.rstrip(". "))[1].lower()
    nested_expect = ext in _NESTED_OOXML_EXTS or plow in links.allowed_chart_xlsx
    part_ct = (
        ct_info["ct_by_part"].get(plow)
        or ct_info["ct_by_part"].get(unquote(plow))
        or ct_info["ct_by_ext"].get("svg")
    )
    is_svg_media = (
        ext == ".svg"
        and plow not in links.non_image_rel_matched
        and unquote(plow) not in links.non_image_rel_targets
        and (part_ct == "image/svg+xml" or (scan.looks_odf and plow.startswith("pictures/")))
    )
    is_empty_odf_cfg = scan.looks_odf and plow.startswith("configurations2/") and info.file_size == 0
    return _PartKind(
        nested_expect=nested_expect,
        is_known_nested=nested_expect or ext in _NESTED_ARCHIVE_EXTS,
        is_svg_media=is_svg_media,
        must_be_xml=(not is_svg_media)
        and (not is_empty_odf_cfg)
        and (plow.endswith((".xml", ".rels")) or plow in links.declared_xml),
    )


def _audit_part(
    scan: PackageScan,
    links: PackageLinks,
    findings: FormulaFindings,
    budget: list[int],
    info: zipfile.ZipInfo,
) -> str | None:
    kind = _part_kind(scan, links, info)
    with scan.zf.open(info, "r") as mf:
        bs = scan.limits.stream(mf, budget=budget)
        head = _read_head(bs)
        looks_xml = (not kind.is_svg_media) and _looks_like_xml_bytes(head)
        if looks_xml and len(head) < 8_192:
            head += bs.read(8_192 - len(head))
        if kind.must_be_xml or (looks_xml and not kind.is_known_nested):
            xml_stream = scan.limits.stream(mf, budget=budget, prefix=head)
            if not _audit_xml_part(scan, findings, info, xml_stream, kind):
                return None
            with scan.zf.open(info, "r") as mf_chk:
                may_be_nested = _may_hold_nested_zip(
                    scan.limits.max_entry_bytes,
                    scan.limits.deadline,
                    scan.limits.cancel_event,
                    kind.is_known_nested,
                    head,
                    mf_chk,
                )
        else:
            may_be_nested = (
                kind.is_known_nested or _looks_like_nested_archive(head, head) or _ends_like_a_zip(bs, head)
            )
        if may_be_nested and scan.on_nested is not None:
            return _audit_nested_archive(scan, info, bs, budget, kind.nested_expect)
    return None


def _read_head(bs: _BoundedZipStream) -> bytes:
    """The first bytes of a part, up to the first ones that are not padding."""
    head = bs.read(512)
    while head and not head.strip(b"\x00 \t\r\n\xef\xbb\xbf\xff\xfe") and len(head) < 65_536:
        more = bs.read(4_096)
        if not more:
            break
        head += more
    return head


def _audit_xml_part(
    scan: PackageScan,
    findings: FormulaFindings,
    info: zipfile.ZipInfo,
    xml_stream: _BoundedZipStream,
    kind: _PartKind,
) -> bool:
    """Audit one part as XML. True when it may be an archive all the same."""
    pname = info.filename
    try:
        guard = _stream_audit_xml_part(
            pname,
            xml_stream,
            findings,
            check_word_fields=True,
            check_ods_formulas=True,
            deadline=scan.limits.deadline,
            cancel_event=scan.limits.cancel_event,
            allow_odf_manifest_doctype=scan.looks_odf and pname.lower() == "meta-inf/manifest.xml",
        )
    except (_FirstViolationError, ValueError, TimeoutError):
        raise
    except Exception:
        if kind.must_be_xml:
            findings.violations.append({"kind": "malformed_xml", "part": pname, "reason": "malformed XML"})
            raise _FirstViolationError from None
        return True
    return bool(guard.saw_eocd)


def _ends_like_a_zip(bs: _BoundedZipStream, head: bytes) -> bool:
    zip_tail = ZipTailBuffer(head)
    while True:
        chunk = bs.read(262_144)
        if not chunk:
            break
        zip_tail.push(chunk)
    return zip_tail.has_eocd()


def _audit_nested_archive(
    scan: PackageScan,
    info: zipfile.ZipInfo,
    bs: _BoundedZipStream,
    budget: list[int],
    nested_expect: bool,
) -> str | None:
    with scan.zf.open(info, "r") as mf2:
        nested_raw = scan.limits.stream(mf2).read(-1)
    extra = max(0, len(nested_raw) - bs.bytes_read)
    budget[0] -= extra
    if budget[0] < 0:
        raise ValueError("Office archive exceeds total decompressed size limit")
    return scan.on_nested(info.filename, nested_raw, nested_expect)
