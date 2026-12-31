from __future__ import annotations

import asyncio
import hashlib
import json
import posixpath
from dataclasses import dataclass
from typing import Any

from conclave_mcp_kit import refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import SandboxPathError, safe_user_path
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office_worker.limits import OfficeWorkerError
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.tools.edit_assets import EditAssets
from sandbox_mcp.tools.loading import _name
from sandbox_mcp.tools.office_files import _load_office_input
from sandbox_mcp.tools.office_run import MadeFile, OfficeRun, OfficeServices, answer_or_stop
from sandbox_mcp.tools.office_saving import _finalize_office_output


@dataclass(frozen=True)
class _EditRequest:
    operations: list[dict[str, Any]]
    path: str | None
    artifact_id: str | None
    output_path: str | None
    title: str | None
    slide_pack: str | None
    export_artifact: bool
    artifact_name: str | None


async def _edit(run: OfficeRun, request: _EditRequest) -> CallToolResult:
    services, call, held = run.services, run.call, run.held
    src_bytes, src_name, pre_labels, src_art = await _load_office_input(
        run.core,
        services.backend,
        services.artifacts,
        services.sessions,
        call,
        held,
        request.path,
        request.artifact_id,
        taint_now=False,
    )
    dest = safe_user_path(
        request.output_path or (request.path if request.path else f"mutated/{posixpath.basename(src_name)}")
    )
    ctx_labels = await run.core.label_set(call.claims.task_id)
    src_art_labels = list(src_art["label_ids"]) if src_art else []
    run.labels = sorted(set(pre_labels) | set(ctx_labels) | set(src_art_labels))
    if not request.operations:
        raise await run.refusal("operations list must not be empty")

    await run.load_export_rules()
    raw_ops_blob = await _check_request(run, request, src_bytes)
    assets = EditAssets(run, request.operations)
    await assets.load(request.slide_pack)

    await services.sessions.taint(call, held, sorted(set(src_art_labels) | set(assets.labels)) or None)
    if src_art and request.artifact_id:
        await services.sessions.record_input(
            held, request.artifact_id, str(src_art["name"]), str(src_art["name"]), src_art_labels
        )
    await run.record_inputs(assets.art_inputs)
    await run.record_pack_read(assets.pack)
    await run.settle_reads()

    src_sha = hashlib.sha256(src_bytes).hexdigest()[:24]
    prov, cited = await run.provenance(
        f"office_mutate:{src_name}:{src_sha}:{dest}:{hashlib.sha256(raw_ops_blob).hexdigest()}:"
        f"{','.join(assets.digests)}"
    )
    params: dict[str, Any] = {
        "filename": src_name,
        "operations": assets.operations,
        "title": request.title,
        **assets.worker_params(),
    }
    try:
        made = await run.run_worker("mutate", params, prov, data=src_bytes, original_bytes=src_bytes)
    except (ValueError, OfficeWorkerError) as exc:
        raise await run.refusal(f"{run.failed}: {exc}") from exc
    if made.blocked:
        raise await run.refusal(made.blocked)
    made.cited = cited
    return await _save_edited_file(run, request, assets, made, src_name, dest)


async def _check_request(run: OfficeRun, request: _EditRequest, src_bytes: bytes) -> bytes:
    raw_ops_blob = json.dumps({"title": request.title, "operations": request.operations}, default=str).encode(
        "utf-8", errors="replace"
    )
    raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_ops_blob, extra_regex=run.extra_rx)
    if raw_blocked:
        raise await run.refusal(raw_blocked)
    try:
        await _run_in_fresh_thread(validate_office_input_bounds, src_bytes)
    except ValueError as exc:
        raise await run.refusal(f"{run.failed}: {exc}") from exc
    return raw_ops_blob


async def _save_edited_file(
    run: OfficeRun, request: _EditRequest, assets: EditAssets, made: MadeFile, src_name: str, dest: str
) -> CallToolResult:
    fmt = made.fmt
    if not dest.lower().endswith(f".{fmt}"):
        dest = f"{posixpath.splitext(dest)[0]}.{fmt}"
    fname = _name(dest, request.artifact_name)
    if not fname.lower().endswith(f".{fmt}"):
        fname = f"{fname}.{fmt}"
    op_count = len(request.operations)
    gate_args: dict[str, Any] = {
        "source": src_name,
        "output_path": dest,
        "name": fname,
        "format": fmt,
        "export_artifact": bool(request.export_artifact),
        "operation_count": op_count,
    }
    if request.artifact_id:
        gate_args["artifact_id"] = request.artifact_id
    processor = made.meta.get("processor")
    return await _finalize_office_output(
        run,
        made,
        tool_name="office_mutate",
        action_label="office mutation",
        dest=dest,
        fname=fname,
        gate_args=gate_args,
        export_artifact=request.export_artifact,
        artifact_title=None,
        parent_artifact_id=request.artifact_id or None,
        event_detail={"source": src_name, "output_path": dest, "operations": op_count},
        ev_title=f"Mutated {fname} ({processor})",
        ev_code=f"# Extend-HQ Office Mutate ({processor}) {src_name} -> {dest}\n# {op_count} operation(s)",
        ev_stdout_prefix=f"Mutated {dest}",
        ev_inputs_prefix=[src_name, *assets.input_names],
        ev_extra=None,
        payload_extra={**made.meta, "source": src_name, "output_path": dest},
        object_ref=f"office:mutate:{fname}",
    )


def add_editing_tools(server, services: OfficeServices, guard) -> None:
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
        request = _EditRequest(
            operations=operations,
            path=path,
            artifact_id=artifact_id,
            output_path=output_path,
            title=title,
            slide_pack=slide_pack,
            export_artifact=export_artifact,
            artifact_name=artifact_name,
        )
        try:
            call = await guard.check("office_mutate")
            async with services.sessions.use(call, "office_mutate") as held:
                run = OfficeRun(services, call, held, failed="office mutate failed")
                return await answer_or_stop(lambda: _edit(run, request))
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except (FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)
