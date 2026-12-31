from __future__ import annotations

import asyncio
import hashlib
import json
import posixpath
from typing import Any

from conclave_mcp_kit import ArtifactStore, CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend, SandboxPathError, safe_user_path
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office_worker.in_sandbox import run_office_in_executor
from sandbox_mcp.office_worker.limits import OfficeWorkerError
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.settings import MAX_PPTX_AUX_ASSETS_BYTES, MAX_PPTX_IMAGES, SERVER
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.loading import _name
from sandbox_mcp.tools.office_assets import _fetch_optional_asset_raw
from sandbox_mcp.tools.office_files import _load_office_input, _stat_local_sandbox_file
from sandbox_mcp.tools.office_saving import _finalize_office_output
from sandbox_mcp.tools.provenance import _provenance_for, _task_created_iso
from sandbox_mcp.tools.results import labeled_error, loadable
from sandbox_mcp.tools.slide_pack_files import _fetch_slide_pack_blob_raw, _resolve_slide_pack_for_call
from sandbox_mcp.tools.worker_results import _verify_and_scan_office_output, _whitelist_worker_meta


def add_editing_tools(
    server,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    artifacts: ArtifactStore | None,
    _mem_source_snapshots,
    _task_created_cache,
    guard,
    sessions,
) -> None:
    @server.tool(
        name="office_mutate",
        description=(
            "Edit, update, or modify an existing Word document (.docx), Excel workbook (.xlsx/.xlsm/.xlsb/.xls), or PowerPoint "
            "deck/template (.pptx/.potx; mutating a .potx emits a .pptx deck) in /work or by artifact_id using Extend-HQ processors (extend-pages, duke-sheets, "
            "extend-slides). Preserves formatting, recalculates Excel formulas, enforces formula & DLP guards, "
            "updates Conclave provenance, verifies round-trip integrity, and optionally exports as a new artifact.\n"
            "Excel operations (each item in `operations` has `op` and optional `sheet`):\n"
            "- set_cell: {op, sheet?, cell, value, style?}\n"
            "- set_cells: {op, sheet?, cells: {'A1': val, ...}}\n"
            "- append_rows: {op, sheet?, rows: [[...], ...], start_col?}\n"
            "- sort_rows: {op, sheet?, start_row, end_row, sort_by_column: 'B'|2, order?: 'asc'|'desc', start_col?, end_col?}\n"
            "- clear_fill: {op, sheet?, range?: 'A1:P15', cell?: 'A1'} (defaults to full used range)\n"
            "- set_cell_style / set_range_style: {op, sheet?, cell|range, style: {font?, fill?, border?, alignment?, number_format?}} (fill: null or {fill_type:'none'} clears fill)\n"
            "- set_column_width / set_row_height / merge_cells / unmerge_cells / freeze_panes / add_sheet / remove_sheet / rename_sheet / define_name\n"
            "Word operations: replace_text, insert_paragraph, update_paragraph, delete_block, append_section, append_table, update_table_cell, add_tracked_insertion, add_tracked_deletion, add_comment.\n"
            "PowerPoint operations:\n"
            "- replace_text: {op, find, replace, slide_index?, source_id?, include_masters?: bool} (auto-fits text to prevent box overflow; set `include_masters: true` to also replace static text on Slide Masters/Layouts)\n"
            "- update_shape_text: {op, slide_index, source_id?|shape_name?, text?|paragraphs?}\n"
            "- update_table_cell: {op, slide_index, table_index?, row, col, text}\n"
            "- set_speaker_notes: {op, slide_index, notes}\n"
            "- add_slide: {op, heading, layout?, bullets?, text?, metrics?, chart?, table?, columns?, icon_items?, steps?, callout?, image?: {path?|artifact_id?}, insert_at?, theme?, brand?, notes?} (automatically inherits deck theme & Slide Layouts)\n"
            "- duplicate_slide: {op, slide_index, insert_at?, copy_notes?, replacements?, shape_updates?, table_updates?, image_path?|image_artifact_id?, notes?}\n"
            "- replace_image: {op, slide_index, image_path?|image_artifact_id?, shape_name?|source_id?|image_index?}\n"
            "- add_image: {op, slide_index, image_path?|image_artifact_id?, x_in?, y_in?, width_in?, height_in?, fit?, name?}\n"
            "- add_icon: {op, slide_index, icon, x_in?, y_in?, size_in?, color?, badge?, badge_color?, name?} (supports corporate slide pack icons when `slide_pack` is passed or a workspace default pack provides a matching `pack:...` icon)\n"
            "- update_theme: {op, colors?: {...}, heading_font?, body_font?, theme_name?}\n"
            "- delete_slide: {op, slide_index} | reorder_slides: {op, order: [...]}"
        ),
    )
    async def office_mutate(
        operations: list[dict[str, Any]],
        path: str | None = None,
        artifact_id: str | None = None,
        output_path: str | None = None,
        title: str | None = None,
        slide_pack: str | None = None,
        export_artifact: bool = True,
        artifact_name: str | None = None,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_mutate")
            async with sessions.use(call, "office_mutate") as held:
                import base64

                src_bytes, src_name, pre_labels, src_art = await _load_office_input(
                    core, backend, artifacts, sessions, call, held, path, artifact_id, taint_now=False
                )
                dest = safe_user_path(
                    output_path or (path if path else f"mutated/{posixpath.basename(src_name)}")
                )
                ctx_labels = await core.label_set(call.claims.task_id)
                src_art_labels = list(src_art["label_ids"]) if src_art else []
                prospective_labels = sorted(set(pre_labels) | set(ctx_labels) | set(src_art_labels))
                if not operations:
                    return await labeled_error(
                        core, call, prospective_labels, "operations list must not be empty"
                    )

                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                raw_ops_blob = json.dumps({"title": title, "operations": operations}, default=str).encode(
                    "utf-8", errors="replace"
                )
                raw_blocked = await asyncio.to_thread(
                    _scan_export_normalized, raw_ops_blob, extra_regex=extra_rx
                )
                if raw_blocked:
                    return await labeled_error(core, call, prospective_labels, raw_blocked)

                try:
                    await _run_in_fresh_thread(validate_office_input_bounds, src_bytes)
                except ValueError as exc:
                    return await labeled_error(core, call, prospective_labels, f"office mutate failed: {exc}")

                op_img_budget: dict[str, Any] = {
                    "total_bytes": 0,
                    "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES,
                    "cache": {},
                }
                op_asset_blobs_b64: dict[str, str] = {}
                resolved_ops: list[dict[str, Any]] = []
                op_extra_labels: list[int] = []
                op_art_inputs: list[tuple[str, dict]] = []
                seen_op_aids: set[str] = set()
                op_input_names: list[str] = []
                op_asset_digests: list[str] = []
                op_img_count = 0
                prospective_set = set(prospective_labels)
                op_img_slots: list[tuple[int, dict[str, Any], tuple[str, str], str | None, str | None]] = []
                unique_op_fetches: dict[tuple[str, str], dict[str, Any]] = {}
                for op_i, raw_op in enumerate(operations):
                    if not isinstance(raw_op, dict):
                        resolved_ops.append(raw_op)
                        continue
                    op_copy = dict(raw_op)
                    if any(op_copy.get(k) is not None for k in ("image_b64", "image_bytes")):
                        return await labeled_error(
                            core,
                            call,
                            sorted(prospective_set),
                            "office mutate failed: pass image_path or image_artifact_id instead of inline image_b64/image_bytes",
                        )
                    op_copy.pop("image_b64", None)
                    op_copy.pop("image_bytes", None)
                    op_copy.pop("image_key", None)
                    op_name = str(op_copy.get("op") or "").strip().lower()
                    img_p = op_copy.pop("image_path", None)
                    img_aid = op_copy.pop("image_artifact_id", None)
                    if img_p is None and img_aid is None and isinstance(op_copy.get("image"), dict):
                        img_spec = op_copy["image"]
                        if img_spec.get("path") or img_spec.get("artifact_id"):
                            img_p = img_spec.get("path")
                            img_aid = img_spec.get("artifact_id")
                    if (
                        img_p is None
                        and img_aid is None
                        and op_name in ("replace_image", "add_image")
                        and (op_copy.get("path") or op_copy.get("artifact_id"))
                    ):
                        img_p = op_copy.pop("path", None)
                        img_aid = op_copy.pop("artifact_id", None)
                    if img_p or img_aid:
                        op_img_count += 1
                        if op_img_count > MAX_PPTX_IMAGES:
                            return await labeled_error(
                                core,
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: at most {MAX_PPTX_IMAGES} images may be attached per call",
                            )
                        kind_lbl = f"operation {op_i} image"
                        if bool(img_p) == bool(img_aid):
                            return await labeled_error(
                                core,
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: {kind_lbl} requires exactly one of path or artifact_id",
                            )
                        if img_p is not None and not isinstance(img_p, str):
                            return await labeled_error(
                                core,
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: {kind_lbl} path must be a string",
                            )
                        if img_aid is not None and not isinstance(img_aid, str):
                            return await labeled_error(
                                core,
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: {kind_lbl} artifact_id must be a string",
                            )
                        if img_aid:
                            fkey = ("art", str(img_aid))
                        else:
                            fkey = ("path", safe_user_path(img_p or ""))
                        op_img_slots.append((op_i, op_copy, fkey, img_p, img_aid))
                        if fkey not in unique_op_fetches:
                            unique_op_fetches[fkey] = {
                                "path": fkey[1] if fkey[0] == "path" else None,
                                "art_id": fkey[1] if fkey[0] == "art" else None,
                                "kind_label": kind_lbl,
                            }
                    resolved_ops.append(op_copy)

                mut_pack_rec: dict[str, Any] | None = None
                mut_pack_key: str | None = None
                mut_pack_is_auto = False
                clean_mut_pack = (slide_pack or "").strip()
                if clean_mut_pack and clean_mut_pack.lower() not in ("none", "off", "false"):
                    try:
                        mut_pack_rec = await _resolve_slide_pack_for_call(core, call, ref=clean_mut_pack)
                    except ValueError as exc:
                        return await labeled_error(
                            core, call, sorted(prospective_set), f"office mutate failed: {exc}"
                        )
                    if mut_pack_rec is None:
                        return await labeled_error(
                            core,
                            call,
                            sorted(prospective_set),
                            "office mutate failed: that corporate slide pack isn't available here",
                        )
                elif any(
                    isinstance(ro, dict)
                    and str(ro.get("op") or "").strip().lower() in ("add_icon", "add_slide")
                    and (
                        str(ro.get("icon") or "")
                        .strip()
                        .lower()
                        .startswith(("pack:", "corp:", "brand:", "template:"))
                        or (
                            isinstance(ro.get("callout"), dict)
                            and str(ro["callout"].get("icon") or "")
                            .strip()
                            .lower()
                            .startswith(("pack:", "corp:", "brand:", "template:"))
                        )
                        or any(
                            isinstance(it, dict)
                            and str(it.get("icon") or "")
                            .strip()
                            .lower()
                            .startswith(("pack:", "corp:", "brand:", "template:"))
                            for key in ("metrics", "columns", "icon_items", "steps")
                            for it in (ro.get(key) or [] if isinstance(ro.get(key), list) else [])
                        )
                    )
                    for ro in operations
                ):
                    try:
                        mut_pack_rec = await _resolve_slide_pack_for_call(core, call, ref=None)
                        mut_pack_is_auto = mut_pack_rec is not None
                    except ValueError:
                        mut_pack_rec = None

                op_fetched: dict[tuple[str, str], Any] = {}
                mp_result: Any = None
                has_mp_fetch = mut_pack_rec is not None and bool(mut_pack_rec.get("template_uri"))
                if unique_op_fetches or has_mp_fetch:
                    op_art_meta: dict[tuple[str, str], dict | None] = {}
                    op_art_fkeys = [k for k, v in unique_op_fetches.items() if v["art_id"]]
                    if op_art_fkeys:
                        msem = asyncio.Semaphore(4)

                        async def _lookup_op_art(
                            fkey: tuple[str, str], aid: str
                        ) -> tuple[tuple[str, str], Any]:
                            async with msem:
                                try:
                                    return fkey, await loadable(core, call, aid)
                                except Exception as exc:
                                    return fkey, exc

                        for fkey, mres in await asyncio.gather(
                            *(_lookup_op_art(k, str(unique_op_fetches[k]["art_id"])) for k in op_art_fkeys)
                        ):
                            if isinstance(mres, Exception):
                                op_fetched[fkey] = mres
                            elif not mres:
                                op_fetched[fkey] = FileNotFoundError(
                                    f"{unique_op_fetches[fkey]['kind_label']} artifact isn't available here"
                                )
                            else:
                                op_art_meta[fkey] = mres

                    pre_op_bytes = 0
                    for fkey, spec in unique_op_fetches.items():
                        if fkey in op_fetched:
                            continue
                        if spec["art_id"]:
                            art_m = op_art_meta.get(fkey)
                            decl = art_m.get("size_bytes") if isinstance(art_m, dict) else None
                            if isinstance(decl, int) and decl >= 0:
                                if decl > 5_000_000:
                                    op_fetched[fkey] = ValueError(
                                        f"{spec['kind_label']} exceeds maximum size (5000000 bytes)"
                                    )
                                    continue
                                pre_op_bytes += decl
                        elif spec["path"]:
                            st_sz = _stat_local_sandbox_file(backend, held, spec["path"])
                            if st_sz is not None:
                                if st_sz > 5_000_000:
                                    op_fetched[fkey] = ValueError(
                                        f"{spec['kind_label']} exceeds maximum size (5000000 bytes)"
                                    )
                                    continue
                                pre_op_bytes += st_sz

                    if pre_op_bytes > op_img_budget["max_total_bytes"]:
                        return await labeled_error(
                            core,
                            call,
                            sorted(prospective_set),
                            f"office mutate failed: total attached assets exceed maximum aggregate size ({op_img_budget['max_total_bytes']} bytes)",
                        )

                    mut_sem = asyncio.Semaphore(4)
                    op_running_bytes = 0

                    async def _fetch_op_img(
                        fkey: tuple[str, str], spec: dict[str, Any]
                    ) -> tuple[tuple[str, str], Any]:
                        nonlocal op_running_bytes
                        async with mut_sem:
                            remaining = op_img_budget["max_total_bytes"] - op_running_bytes
                            if remaining <= 0:
                                return fkey, ValueError(
                                    f"total attached assets exceed maximum aggregate size ({op_img_budget['max_total_bytes']} bytes)"
                                )
                            eff_max = min(5_000_000, remaining)
                            try:
                                res = await _fetch_optional_asset_raw(
                                    core,
                                    backend,
                                    artifacts,
                                    call,
                                    held,
                                    path=spec["path"],
                                    artifact_id=spec["art_id"],
                                    max_bytes=eff_max,
                                    kind_label=spec["kind_label"],
                                    preloaded_art=op_art_meta.get(fkey),
                                )
                                op_running_bytes += len(res[0])
                                return fkey, res
                            except Exception as exc:
                                return fkey, exc

                    async def _fetch_mut_pack() -> Any:
                        assert mut_pack_rec is not None
                        async with mut_sem:
                            try:
                                return await _fetch_slide_pack_blob_raw(
                                    artifacts,
                                    str(mut_pack_rec["template_uri"]),
                                    max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
                                    kind_label="corporate slide pack template",
                                )
                            except Exception as exc:
                                return exc

                    pending_op = [(k, v) for k, v in unique_op_fetches.items() if k not in op_fetched]
                    img_coros = [_fetch_op_img(k, v) for k, v in pending_op]
                    if has_mp_fetch:
                        all_res = await asyncio.gather(*img_coros, _fetch_mut_pack())
                        mp_result = all_res[-1]
                        for fkey, res in all_res[:-1]:
                            op_fetched[fkey] = res
                    elif img_coros:
                        for fkey, res in await asyncio.gather(*img_coros):
                            op_fetched[fkey] = res

                for _, _, fkey, _, img_aid in op_img_slots:
                    res = op_fetched.get(fkey)
                    if not isinstance(res, Exception) and res is not None:
                        _, _, ilabels, _ = res
                        prospective_set.update(ilabels)

                for op_i, op_copy, fkey, _, img_aid in op_img_slots:
                    res = op_fetched[fkey]
                    if isinstance(res, Exception):
                        if isinstance(res, (FileNotFoundError, ValueError)):
                            return await labeled_error(
                                core, call, sorted(prospective_set), f"office mutate failed: {res}"
                            )
                        raise res
                    ib, iname, ilabels, iart = res
                    ccache = op_img_budget["cache"]
                    if fkey in ccache:
                        ikey = ccache[fkey]
                    else:
                        if op_img_budget["total_bytes"] + len(ib) > op_img_budget["max_total_bytes"]:
                            return await labeled_error(
                                core,
                                call,
                                sorted(prospective_set),
                                f"office mutate failed: total attached assets exceed maximum aggregate size ({op_img_budget['max_total_bytes']} bytes)",
                            )
                        op_img_budget["total_bytes"] += len(ib)
                        ikey = f"b{len(ccache)}"
                        ccache[fkey] = ikey
                    if ikey not in op_asset_blobs_b64:
                        op_asset_blobs_b64[ikey] = base64.b64encode(ib).decode("ascii")
                    op_copy["image_key"] = ikey
                    op_extra_labels.extend(ilabels)
                    prospective_set.update(ilabels)
                    if iart and img_aid and str(img_aid) not in seen_op_aids:
                        seen_op_aids.add(str(img_aid))
                        op_art_inputs.append((str(img_aid), iart))
                    if iname not in op_input_names:
                        op_input_names.append(iname)
                    op_asset_digests.append(f"op{op_i}:{hashlib.sha256(ib).hexdigest()[:16]}")

                if has_mp_fetch and mut_pack_rec is not None:
                    try:
                        if isinstance(mp_result, Exception):
                            raise mp_result
                        mp_bytes: bytes = mp_result
                        await _run_in_fresh_thread(validate_office_input_bounds, mp_bytes)
                        mp_key = "pk0"
                    except (FileNotFoundError, OSError, ValueError) as exc:
                        if mut_pack_is_auto:
                            mut_pack_rec = None
                            mp_bytes = b""
                            mp_key = ""
                        else:
                            return await labeled_error(
                                core, call, sorted(prospective_set), f"office mutate failed: {exc}"
                            )
                    if mut_pack_rec is not None and mp_key:
                        op_asset_blobs_b64[mp_key] = base64.b64encode(mp_bytes).decode("ascii")
                        mut_pack_key = mp_key
                        mp_labels = [int(x) for x in (mut_pack_rec.get("label_ids") or [])]
                        op_extra_labels.extend(mp_labels)
                        prospective_set.update(mp_labels)
                        op_input_names.append(f"slide_pack:{mut_pack_rec.get('slug')}")
                        op_asset_digests.append(
                            f"pack:{mut_pack_rec.get('pack_id')}:v{mut_pack_rec.get('version', 1)}:{hashlib.sha256(mp_bytes).hexdigest()[:16]}"
                        )

                all_new_labels = sorted(set(src_art_labels) | set(op_extra_labels))
                await sessions.taint(call, held, all_new_labels or None)
                if src_art and artifact_id:
                    await sessions.record_input(
                        held, artifact_id, str(src_art["name"]), str(src_art["name"]), src_art_labels
                    )
                for art_id_in, art_rec in op_art_inputs:
                    await sessions.record_input(
                        held,
                        art_id_in,
                        str(art_rec["name"]),
                        str(art_rec["name"]),
                        list(art_rec["label_ids"]),
                    )
                if mut_pack_rec is not None:
                    mp_labels_rec = sorted({int(x) for x in (mut_pack_rec.get("label_ids") or [])})
                    if mp_labels_rec:
                        await core.record_reads(
                            call.claims.task_id,
                            SERVER,
                            [
                                {
                                    "label_id": lid,
                                    "object_ref": f"slide_pack:{mut_pack_rec.get('pack_id')}@v{mut_pack_rec.get('version', 1)}",
                                }
                                for lid in mp_labels_rec
                            ],
                        )
                labels = await sessions.sync_reads(call, held)

                created_iso = await _task_created_iso(core, _task_created_cache, call)
                src_sha = hashlib.sha256(src_bytes).hexdigest()[:24]
                snap_key = (
                    f"office_mutate:{src_name}:{src_sha}:{dest}:{hashlib.sha256(raw_ops_blob).hexdigest()}:"
                    f"{','.join(op_asset_digests)}"
                )
                prov, cited = await _provenance_for(
                    core,
                    store,
                    _mem_source_snapshots,
                    call,
                    created_iso=created_iso,
                    include_sources=True,
                    snapshot_key=snap_key,
                )
                mutate_params: dict[str, Any] = {
                    "filename": src_name,
                    "operations": resolved_ops,
                    "title": title,
                    **({"asset_blobs_b64": op_asset_blobs_b64} if op_asset_blobs_b64 else {}),
                    **({"pack_template_key": mut_pack_key} if mut_pack_key else {}),
                }
                try:
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "mutate",
                        data=src_bytes,
                        params=dict(mutate_params),
                        provenance=prov,
                    )
                    out_bytes: bytes = worker_res["data"]
                    meta_info: dict[str, Any] = _whitelist_worker_meta(worker_res.get("meta"))
                    fmt: str = str(worker_res["format"]).lower()
                    if fmt not in ("docx", "xlsx", "pptx"):
                        raise ValueError("unsupported Office format")
                    dlp_blocked = await _run_in_fresh_thread(
                        _verify_and_scan_office_output,
                        out_bytes,
                        original_bytes=src_bytes,
                        fmt=fmt,
                        expected_provenance=prov,
                        extra_regex=extra_rx,
                    )
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(core, call, labels, f"office mutate failed: {exc}")
                if dlp_blocked:
                    return await labeled_error(core, call, labels, dlp_blocked)

                if not dest.lower().endswith(f".{fmt}"):
                    dest = f"{posixpath.splitext(dest)[0]}.{fmt}"
                fname = _name(dest, artifact_name)
                if not fname.lower().endswith(f".{fmt}"):
                    fname = f"{fname}.{fmt}"
                gate_args: dict[str, Any] = {
                    "source": src_name,
                    "output_path": dest,
                    "name": fname,
                    "format": fmt,
                    "export_artifact": bool(export_artifact),
                    "operation_count": len(operations),
                }
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                return await _finalize_office_output(
                    core,
                    backend,
                    store,
                    artifacts,
                    _mem_source_snapshots,
                    sessions,
                    call,
                    held,
                    labels,
                    tool_name="office_mutate",
                    action_label="office mutation",
                    data=out_bytes,
                    fmt=fmt,
                    dest=dest,
                    fname=fname,
                    extra_rx=extra_rx,
                    created_iso=created_iso,
                    prov=prov,
                    gate_args=gate_args,
                    export_artifact=export_artifact,
                    artifact_title=None,
                    parent_artifact_id=artifact_id or None,
                    event_detail={"source": src_name, "output_path": dest, "operations": len(operations)},
                    ev_title=f"Mutated {fname} ({meta_info.get('processor')})",
                    ev_code=f"# Extend-HQ Office Mutate ({meta_info.get('processor')}) {src_name} -> {dest}\n# {len(operations)} operation(s)",
                    ev_stdout_prefix=f"Mutated {dest}",
                    ev_inputs_prefix=[src_name, *op_input_names],
                    ev_extra=None,
                    payload_extra={**meta_info, "source": src_name, "output_path": dest},
                    object_ref=f"office:mutate:{fname}",
                    cited=cited,
                    pre_scanned=True,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except (FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)
