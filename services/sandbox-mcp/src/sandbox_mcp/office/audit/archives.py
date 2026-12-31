from __future__ import annotations

import io
import posixpath
import threading
import zipfile
from typing import Any

from sandbox_mcp.office.audit.content_types import (
    _SPREADSHEET_REL_SUFFIXES,
    _iter_rels_stream,
    _resolve_ooxml_rel_target,
)
from sandbox_mcp.office.audit.dangerous_parts import (
    _audit_plain_zip_entries,
    _find_dangerous_parts,
    _read_content_types,
)
from sandbox_mcp.office.audit.limits import _MAX_AUDIT_RELS, _MAX_METADATA_PART_BYTES
from sandbox_mcp.office.audit.nested_archives import (
    _NESTED_ARCHIVE_EXTS,
    _NESTED_OOXML_EXTS,
    _looks_like_nested_archive,
    _may_hold_nested_zip,
)
from sandbox_mcp.office.audit.streams import _BoundedZipStream, _check_audit_abort, _looks_like_xml_bytes
from sandbox_mcp.office.audit.violations import _FirstViolationError
from sandbox_mcp.office.audit.xml_parts import _finalize_xml_formula_audit, _stream_audit_xml_part
from sandbox_mcp.office.sanitizing.relationships import _owner_part_from_rels_path
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office.zip_files.end_record import ZipTailBuffer


def _note_relationship_target(
    ct_info: dict[str, Any],
    spreadsheet_rel_targets: set[str],
    non_image_rel_targets: set[str],
    has_binary_workbook,
    res_low,
    rsuffix,
):
    if rsuffix in _SPREADSHEET_REL_SUFFIXES:
        spreadsheet_rel_targets.add(res_low)
    if rsuffix != "image":
        non_image_rel_targets.add(res_low)
    if rsuffix in ("officedocument", "workbook"):
        tgt_ext = posixpath.splitext(res_low)[1].lstrip(".").lower()
        is_non_xml_wb = (
            tgt_ext == "bin"
            or res_low in ct_info["non_xml_parts"]
            or (tgt_ext in ct_info["non_xml_exts"] and res_low not in ct_info["xml_parts"])
        )
        if is_non_xml_wb:
            has_binary_workbook = True
    return has_binary_workbook


def _index_unquoted_names(info_by_low: dict[str, zipfile.ZipInfo], ct_info: dict[str, Any]):
    from urllib.parse import unquote

    unquoted_to_lows: dict[str, list[str]] = {}
    for low in info_by_low:
        unquoted_to_lows.setdefault(unquote(low), []).append(low)
    declared_xml: set[str] = set()
    for ct_p in ct_info["xml_parts"]:
        declared_xml.add(ct_p)
        for m_low in unquoted_to_lows.get(ct_p, ()):
            declared_xml.add(m_low)
    for low in info_by_low:
        ext = posixpath.splitext(low)[1].lstrip(".").lower()
        if ext and ext in ct_info["xml_exts"] and low not in ct_info["non_xml_parts"]:
            declared_xml.add(low)
    return unquoted_to_lows, unquote, declared_xml


def _finish_formula_audit(
    deadline: float | None,
    cancel_event: threading.Event | None,
    violations: list[dict[str, Any]],
    defined_entries: list[tuple[str, str, str]],
    declared_names: set[str],
    safe_names: set[str],
    deferred_formulas: list[tuple[str, str | None, str, str]],
    pivot_field_names_lower: set[str],
    pivot_item_names_lower: set[str],
) -> str | None:
    _finalize_xml_formula_audit(
        defined_entries,
        declared_names,
        safe_names,
        deferred_formulas,
        violations,
        deadline=deadline,
        cancel_event=cancel_event,
        pivot_field_names_lower=pivot_field_names_lower,
        pivot_item_names_lower=pivot_item_names_lower,
    )
    if violations:
        first = violations[0]
        if first.get("kind") == "word_field":
            return f"Office export blocked: disallowed active content or external relationships ({first.get('part')}:fields)"
        loc = first.get("part") or first.get("sheet") or "workbook"
        if first.get("cell"):
            loc = f"{loc}!{first['cell']}"
        elif first.get("name"):
            loc = f"{loc} definedName={first['name']}"
        detail = first.get("reason") or first.get("kind") or "disallowed formula"
        return f"workbook export blocked: disallowed Excel formula at {loc} ({detail})"
    return None


def audit_ooxml_zip_stream(
    raw: bytes,
    *,
    expect_ooxml: bool,
    max_input_bytes: int = 100_000_000,
    max_entries: int = 10_000,
    max_entry_bytes: int = 60_000_000,
    max_total_bytes: int = 120_000_000,
    max_ratio: int = 500,
    on_nested: Any | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """Memory-bounded, streaming OOXML + general-ZIP export auditor (H-1, M-1, M-6, Lows).

    Never materializes large XML worksheets into Python `bytes` or full DOMs:
    - Streams `[Content_Types].xml`, `*.rels`, Excel formulas, and Word fields via `lxml.iterparse` in O(1) RAM.
    - Detects binary `.xlsb` workbooks from parsed `[Content_Types].xml` AND `.rels` targets (catches `b&#105;nary`,
      UTF-16, and renamed `xl/wb.bin`), and ONLY allows binary spreadsheet parts to skip XML parsing when the
      `duke_sheets` binary audit actually ran and succeeded (M-1).
    - Allows ordinary non-OOXML ZIPs with case-differing names (`README.md` + `readme.md`), while rejecting
      case-insensitive duplicates in OOXML packages.
    - Allows clean native PowerPoint AND Word chart `.xlsx` embeddings (including `%20`-encoded targets) and
      recursively audits EVERY nested archive/Office file anywhere in the ZIP (including `xl/media/` and ZIPs
      containing decoy paths like `ppt/notes.txt`).
    """
    try:
        validate_office_input_bounds(
            raw,
            max_input_bytes=max_input_bytes,
            max_entries=max_entries,
            max_entry_bytes=max_entry_bytes,
            max_total_bytes=max_total_bytes,
            max_ratio=max_ratio,
        )
    except Exception as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"

    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            infos = zf.infolist()
            exact_seen: set[str] = set()
            lower_seen: set[str] = set()
            has_ci_dupe: str | None = None
            info_by_low: dict[str, zipfile.ZipInfo] = {}
            for info in infos:
                if info.filename in exact_seen:
                    return f"workbook export blocked: unreadable or unsafe archive (duplicate entry: {info.filename})"
                exact_seen.add(info.filename)
                low = info.filename.lower()
                if low in lower_seen and has_ci_dupe is None:
                    has_ci_dupe = info.filename
                lower_seen.add(low)
                info_by_low[low] = info

            looks_ooxml = "[content_types].xml" in info_by_low or any(
                p in ("xl/workbook.xml", "xl/workbook.bin", "word/document.xml", "ppt/presentation.xml")
                or (p.startswith(("xl/", "word/", "ppt/", "_rels/")) and p.endswith((".xml", ".rels")))
                for p in info_by_low
            )
            looks_odf = "meta-inf/manifest.xml" in info_by_low or (
                "mimetype" in info_by_low and "content.xml" in info_by_low
            )

            if not looks_ooxml and not looks_odf:
                return _audit_plain_zip_entries(
                    expect_ooxml,
                    max_entry_bytes,
                    max_total_bytes,
                    on_nested,
                    deadline,
                    cancel_event,
                    zf,
                    infos,
                )

            if has_ci_dupe is not None:
                return (
                    f"workbook export blocked: unreadable or unsafe archive (duplicate entry: {has_ci_dupe})"
                )
            if looks_odf:
                for low, info in info_by_low.items():
                    if low.startswith(("basic/", "scripts/", "dialogs/")):
                        return f"Office export blocked: disallowed active content ({info.filename})"

            seen_ns_prefixes: set[str] = set()
            seen_ns_uris: set[str] = set()
            ct_info: dict[str, Any] = {
                "xml_parts": set(),
                "xml_exts": set(),
                "non_xml_parts": set(),
                "non_xml_exts": set(),
                "ct_by_part": {},
                "ct_by_ext": {},
                "bad_cts": [],
                "has_binary_workbook": False,
            }
            if "[content_types].xml" in info_by_low:
                try:
                    ct_info = _read_content_types(
                        max_entry_bytes,
                        deadline,
                        cancel_event,
                        zf,
                        info_by_low,
                        seen_ns_prefixes,
                        seen_ns_uris,
                    )
                except TimeoutError:
                    raise
                except Exception as exc:
                    return f"Office export blocked: malformed OOXML package ({exc})"
                if ct_info["bad_cts"]:
                    return (
                        "Office export blocked: disallowed active content or external relationships "
                        f"({', '.join(ct_info['bad_cts'][:4])})"
                    )

            has_ppt_main = "ppt/presentation.xml" in info_by_low
            has_word_main = "word/document.xml" in info_by_low
            chart_pkg_targets: set[str] = set()
            non_chart_emb_targets: set[str] = set()
            rels_records: list[tuple[str, str | None, str, str, str, str]] = []
            spreadsheet_rel_targets: set[str] = set()
            non_image_rel_targets: set[str] = set()
            has_binary_workbook = "xl/workbook.bin" in info_by_low or bool(ct_info["has_binary_workbook"])

            for low, info in info_by_low.items():
                if not low.endswith(".rels"):
                    continue
                owner = _owner_part_from_rels_path(info.filename)
                try:
                    with zf.open(info, "r") as rf:
                        for rid, rtype, target, tmode in _iter_rels_stream(
                            _BoundedZipStream(
                                rf,
                                max_entry_bytes=min(max_entry_bytes, _MAX_METADATA_PART_BYTES),
                                deadline=deadline,
                                cancel_event=cancel_event,
                            ),
                            deadline=deadline,
                            cancel_event=cancel_event,
                            seen_ns_prefixes=seen_ns_prefixes,
                            seen_ns_uris=seen_ns_uris,
                        ):
                            if len(rels_records) >= _MAX_AUDIT_RELS:
                                return (
                                    "Office export blocked: malformed OOXML package (excessive relationships)"
                                )
                            rels_records.append((info.filename, owner, rid, rtype, target, tmode))
                            if tmode == "external":
                                continue
                            res = _resolve_ooxml_rel_target(owner, target)
                            if not res:
                                continue
                            res_low = res.lower()
                            rsuffix = rtype.lower().rsplit("/", 1)[-1]
                            is_ppt_chart = (
                                has_ppt_main
                                and low.startswith("ppt/charts/_rels/")
                                and rsuffix == "package"
                                and res_low.startswith("ppt/embeddings/")
                                and res_low.endswith(".xlsx")
                            )
                            is_word_chart = (
                                has_word_main
                                and low.startswith("word/charts/_rels/")
                                and rsuffix == "package"
                                and res_low.startswith("word/embeddings/")
                                and res_low.endswith(".xlsx")
                            )
                            if is_ppt_chart or is_word_chart:
                                chart_pkg_targets.add(res_low)
                            elif "/embeddings/" in res_low or res_low.startswith(
                                ("ppt/embeddings/", "word/embeddings/")
                            ):
                                non_chart_emb_targets.add(res_low)
                            has_binary_workbook = _note_relationship_target(
                                ct_info,
                                spreadsheet_rel_targets,
                                non_image_rel_targets,
                                has_binary_workbook,
                                res_low,
                                rsuffix,
                            )
                except TimeoutError:
                    raise
                except Exception as exc:
                    return f"Office export blocked: malformed OOXML package ({exc})"

            allowed_chart_xlsx = chart_pkg_targets - non_chart_emb_targets

            decided = _find_dangerous_parts(info_by_low, rels_records, allowed_chart_xlsx)
            if decided is not None:
                return decided

            if has_binary_workbook:
                return (
                    "workbook export blocked: binary Excel (.xlsb) exports are not supported; "
                    "save and export as .xlsx instead"
                )

            unquoted_to_lows, unquote, declared_xml = _index_unquoted_names(info_by_low, ct_info)
            spreadsheet_rel_matched: set[str] = set()
            for res_low in spreadsheet_rel_targets:
                matched_lows = [res_low] if res_low in info_by_low else unquoted_to_lows.get(res_low, [])
                if not matched_lows:
                    return f"Office export blocked: worksheet relationship target missing from archive ({res_low})"
                declared_xml.update(matched_lows)
                spreadsheet_rel_matched.update(matched_lows)
            non_image_rel_matched: set[str] = set(spreadsheet_rel_matched)
            for res_low in non_image_rel_targets:
                matched_lows = [res_low] if res_low in info_by_low else unquoted_to_lows.get(res_low, [])
                non_image_rel_matched.update(matched_lows)

            violations: list[dict[str, Any]] = []
            defined_entries: list[tuple[str, str, str]] = []
            declared_names: set[str] = set()
            declared_names_lower: set[str] = set()
            safe_names: set[str] = set()
            safe_names_lower: set[str] = set()
            deferred_formulas: list[tuple[str, str | None, str, str]] = []
            seen_deferred: set[tuple[str, str]] = set()
            seen_tags: set[Any] = set()
            seen_attrs: set[Any] = set()
            pivot_field_names_lower: set[str] = set()
            pivot_item_names_lower: set[str] = set()
            budget = [max_total_bytes]

            ordered_infos = sorted(
                infos,
                key=lambda i: (
                    0
                    if "workbook" in i.filename.lower()
                    else (1 if "worksheet" not in i.filename.lower() else 2),
                    i.filename,
                ),
            )
            for info in ordered_infos:
                _check_audit_abort(deadline, cancel_event)
                if info.is_dir():
                    continue
                pname = info.filename
                plow = pname.lower()
                if plow == "[content_types].xml":
                    continue
                ext = posixpath.splitext(pname.rstrip(". "))[1].lower()
                nested_expect = ext in _NESTED_OOXML_EXTS or plow in allowed_chart_xlsx
                is_known_nested = nested_expect or ext in _NESTED_ARCHIVE_EXTS
                part_ct = (
                    ct_info["ct_by_part"].get(plow)
                    or ct_info["ct_by_part"].get(unquote(plow))
                    or ct_info["ct_by_ext"].get("svg")
                )
                is_svg_media = (
                    ext == ".svg"
                    and plow not in non_image_rel_matched
                    and unquote(plow) not in non_image_rel_targets
                    and (part_ct == "image/svg+xml" or (looks_odf and plow.startswith("pictures/")))
                )
                is_empty_odf_cfg = looks_odf and plow.startswith("configurations2/") and info.file_size == 0
                must_be_xml = (
                    (not is_svg_media)
                    and (not is_empty_odf_cfg)
                    and (plow.endswith((".xml", ".rels")) or plow in declared_xml)
                )
                check_word = True

                with zf.open(info, "r") as mf:
                    bs = _BoundedZipStream(
                        mf,
                        max_entry_bytes=max_entry_bytes,
                        budget=budget,
                        deadline=deadline,
                        cancel_event=cancel_event,
                    )
                    head = bs.read(512)
                    while head and not head.strip(b"\x00 \t\r\n\xef\xbb\xbf\xff\xfe") and len(head) < 65_536:
                        more = bs.read(4_096)
                        if not more:
                            break
                        head += more
                    looks_xml = (not is_svg_media) and _looks_like_xml_bytes(head)
                    if looks_xml and len(head) < 8_192:
                        more_xml = bs.read(8_192 - len(head))
                        if more_xml:
                            head += more_xml
                    fell_through_to_nested = False
                    if must_be_xml or (looks_xml and not is_known_nested):
                        xml_stream = _BoundedZipStream(
                            mf,
                            max_entry_bytes=max_entry_bytes,
                            budget=budget,
                            prefix=head,
                            deadline=deadline,
                            cancel_event=cancel_event,
                        )
                        try:
                            guard_s = _stream_audit_xml_part(
                                pname,
                                xml_stream,
                                defined_entries=defined_entries,
                                declared_names=declared_names,
                                safe_names=safe_names,
                                deferred_formulas=deferred_formulas,
                                violations=violations,
                                check_word_fields=check_word,
                                stop_on_violation=True,
                                seen_deferred=seen_deferred,
                                declared_names_lower=declared_names_lower,
                                safe_names_lower=safe_names_lower,
                                deadline=deadline,
                                cancel_event=cancel_event,
                                check_ods_formulas=True,
                                seen_tags=seen_tags,
                                seen_attrs=seen_attrs,
                                seen_ns_prefixes=seen_ns_prefixes,
                                seen_ns_uris=seen_ns_uris,
                                pivot_field_names_lower=pivot_field_names_lower,
                                pivot_item_names_lower=pivot_item_names_lower,
                                allow_odf_manifest_doctype=looks_odf and plow == "meta-inf/manifest.xml",
                            )
                            if guard_s.saw_eocd:
                                fell_through_to_nested = True
                        except _FirstViolationError:
                            break
                        except (ValueError, TimeoutError):
                            raise
                        except Exception:
                            if must_be_xml:
                                violations.append(
                                    {"kind": "malformed_xml", "part": pname, "reason": "malformed XML"}
                                )
                                break
                            fell_through_to_nested = True
                        if not fell_through_to_nested:
                            continue

                    if fell_through_to_nested:
                        with zf.open(info, "r") as mf_chk:
                            may_be_nested = _may_hold_nested_zip(
                                max_entry_bytes, deadline, cancel_event, is_known_nested, head, mf_chk
                            )
                    else:
                        may_be_nested = is_known_nested or _looks_like_nested_archive(head, head)
                        if not may_be_nested:
                            zip_tail = ZipTailBuffer(head)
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
                        err = on_nested(pname, nested_raw, nested_expect)
                        if err:
                            return err

            return _finish_formula_audit(
                deadline,
                cancel_event,
                violations,
                defined_entries,
                declared_names,
                safe_names,
                deferred_formulas,
                pivot_field_names_lower,
                pivot_item_names_lower,
            )
    except TimeoutError as exc:
        return f"workbook export blocked: {exc}"
    except ValueError as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError, OSError) as exc:
        return f"workbook export blocked: unreadable or unsafe archive ({exc})"
