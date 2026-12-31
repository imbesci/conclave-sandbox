from __future__ import annotations

import posixpath
import threading
import zipfile
from typing import Any

from sandbox_mcp.office.audit.content_types import _parse_content_types_stream, _resolve_ooxml_rel_target
from sandbox_mcp.office.audit.flat_odf import stream_looks_like_flat_odf
from sandbox_mcp.office.audit.limits import _MAX_METADATA_PART_BYTES
from sandbox_mcp.office.audit.nested_archives import (
    _NESTED_ARCHIVE_EXTS,
    _NESTED_OOXML_EXTS,
    _looks_like_nested_archive,
)
from sandbox_mcp.office.audit.streams import _BoundedZipStream, _check_audit_abort
from sandbox_mcp.office.sanitizing.word_fields import _is_safe_external_hyperlink
from sandbox_mcp.office.xml_names import _DANGEROUS_REL_SUFFIXES
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer


def _audit_plain_zip_entries(
    expect_ooxml: bool,
    max_entry_bytes: int,
    max_total_bytes: int,
    on_nested: Any | None,
    deadline: float | None,
    cancel_event: threading.Event | None,
    zf,
    infos,
) -> str | None:
    if expect_ooxml:
        return "workbook export blocked: missing OOXML package structure"
    budget = [max_total_bytes]
    for info in infos:
        _check_audit_abort(deadline, cancel_event)
        if info.is_dir():
            continue
        ext = posixpath.splitext(info.filename.rstrip(". "))[1].lower()
        nested_expect = ext in _NESTED_OOXML_EXTS
        is_known_nested = nested_expect or ext in _NESTED_ARCHIVE_EXTS
        with zf.open(info, "r") as mf:
            bs = _BoundedZipStream(
                mf,
                max_entry_bytes=max_entry_bytes,
                budget=budget,
                deadline=deadline,
                cancel_event=cancel_event,
            )
            head = bs.read(512)
            zip_tail = ZipTailBuffer(head)
            is_nested_fodf = not is_known_nested and stream_looks_like_flat_odf(
                head, bs, on_chunk=zip_tail.push, deadline=deadline, cancel_event=cancel_event
            )
            if is_nested_fodf:
                nested_expect = True
            may_be_nested = is_known_nested or is_nested_fodf or _looks_like_nested_archive(head, head)
            if not may_be_nested:
                while True:
                    chunk = bs.read(262_144)
                    if not chunk:
                        break
                    zip_tail.push(chunk)
                may_be_nested = zip_tail.has_eocd()
            if may_be_nested and on_nested is not None:
                with zf.open(info, "r") as mf2:
                    nested_raw = _BoundedZipStream(
                        mf2,
                        max_entry_bytes=max_entry_bytes,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    ).read(-1)
                extra = max(0, len(nested_raw) - bs.bytes_read)
                budget[0] -= extra
                if budget[0] < 0:
                    raise ValueError("Office archive exceeds total decompressed size limit")
                err = on_nested(info.filename, nested_raw, nested_expect)
                if err:
                    return err
    return None


def _scan_for_dangerous_parts(
    info_by_low: dict[str, zipfile.ZipInfo],
    rels_records: list[tuple[str, str | None, str, str, str, str]],
    allowed_chart_xlsx,
    dangerous_part_prefixes,
):
    dangerous_exact = {
        "word/vbaproject.bin",
        "word/vbadata.xml",
        "ppt/vbaproject.bin",
        "xl/vbaproject.bin",
        "xl/connections.xml",
    }
    for low, info in info_by_low.items():
        if low in allowed_chart_xlsx:
            continue
        if (
            low in dangerous_exact
            or (low.endswith(".bin") and "vba" in low)
            or any(low.startswith(p) for p in dangerous_part_prefixes)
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
            return (
                "Office export blocked: disallowed active content or external relationships "
                f"({info.filename})"
            )

    for rpath, owner, rid, rtype, target, tmode in rels_records:
        rlow = rtype.lower()
        rsuffix = rlow.rsplit("/", 1)[-1]
        tlow = target.lower()
        resolved_target = _resolve_ooxml_rel_target(owner, target) if tmode != "external" else None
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
            return (
                f"Office export blocked: disallowed active content or external relationships ({rpath}:{rid})"
            )


def _find_dangerous_parts(
    info_by_low: dict[str, zipfile.ZipInfo],
    rels_records: list[tuple[str, str | None, str, str, str, str]],
    allowed_chart_xlsx,
):
    dangerous_part_prefixes = (
        "word/activex/",
        "ppt/activex/",
        "xl/activex/",
        "word/embeddings/",
        "ppt/embeddings/",
        "xl/embeddings/",
        "xl/externallinks/",
        "xl/macrosheets/",
        "xl/dialogsheets/",
        "xl/querytables/",
        "customui/",
    )
    decided = _scan_for_dangerous_parts(
        info_by_low, rels_records, allowed_chart_xlsx, dangerous_part_prefixes
    )
    if decided is not None:
        return decided


def _read_content_types(
    max_entry_bytes: int,
    deadline: float | None,
    cancel_event: threading.Event | None,
    zf,
    info_by_low: dict[str, zipfile.ZipInfo],
    seen_ns_prefixes: set[str],
    seen_ns_uris: set[str],
) -> dict[str, Any]:
    with zf.open(info_by_low["[content_types].xml"], "r") as ctf:
        ct_info = _parse_content_types_stream(
            _BoundedZipStream(
                ctf,
                max_entry_bytes=min(max_entry_bytes, _MAX_METADATA_PART_BYTES),
                deadline=deadline,
                cancel_event=cancel_event,
            ),
            deadline=deadline,
            cancel_event=cancel_event,
            seen_ns_prefixes=seen_ns_prefixes,
            seen_ns_uris=seen_ns_uris,
        )
    return ct_info
