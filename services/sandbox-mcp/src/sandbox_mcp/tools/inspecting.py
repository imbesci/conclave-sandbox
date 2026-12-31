from __future__ import annotations

import base64
import logging
import posixpath
from typing import Any, Literal

from conclave_mcp_kit import ArtifactStore, CoreClient, refused, text_result
from mcp.types import CallToolResult, ImageContent

from sandbox_mcp.backends import Backend, SandboxPathError
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.office_worker.in_sandbox import run_office_in_executor
from sandbox_mcp.office_worker.limits import OfficeWorkerError
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.approvals import _check_gate
from sandbox_mcp.tools.loading import _name
from sandbox_mcp.tools.office_files import _load_office_input
from sandbox_mcp.tools.results import _redact_evidence_text, labeled_error, out
from sandbox_mcp.tools.worker_results import _cap_server_inspect_payload, _sanitize_qa_report

log = logging.getLogger("conclave.sandbox.server")


def add_inspecting_tools(
    server,
    core: CoreClient | None,
    backend: Backend | None,
    store: SandboxStore | None,
    artifacts: ArtifactStore | None,
    guard,
    sessions,
) -> None:
    async def _run_office_read(
        tool_name: str,
        worker_op: str,
        *,
        path: str | None,
        artifact_id: str | None,
        action_label: str,
        worker_params: dict[str, Any],
        event_detail: dict[str, Any] | None = None,
        with_evidence: bool = False,
    ) -> CallToolResult:
        try:
            call = await guard.check(tool_name)
            async with sessions.use(call, tool_name) as held:
                data, src_name, pre_labels, art = await _load_office_input(
                    core, backend, artifacts, sessions, call, held, path, artifact_id, taint_now=False
                )
                gate_args: dict[str, Any] = {"name": src_name, "bytes": len(data)}
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                else:
                    gate_args["path"] = src_name
                gated = await _check_gate(
                    core, call, f"sandbox.{tool_name}", gate_args, pre_labels, action_label=action_label
                )
                if gated is not None:
                    return gated

                await sessions.taint(call, held, art["label_ids"] if art else None)
                if art and artifact_id:
                    await sessions.record_input(
                        held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"])
                    )
                labels = await sessions.sync_reads(call, held)
                try:
                    await _run_in_fresh_thread(validate_office_input_bounds, data)
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        worker_op,
                        data=data,
                        params={"filename": src_name, **worker_params},
                    )
                    result_obj = _cap_server_inspect_payload(worker_res["result"])
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(core, call, labels, f"{action_label} failed: {exc}")

                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    tool_name,
                    {"source": src_name, **(event_detail or {"bytes": len(data)})},
                    root_task_id=call.claims.root_task,
                )
                if not with_evidence:
                    return await out(core, call, held, labels, {**result_obj, "source": src_name})
                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                safe_src = _redact_evidence_text(src_name, 300, extra_rx)
                ev = {
                    "kind": "sandbox_cell",
                    "title": _redact_evidence_text(
                        f"Office inspect {posixpath.basename(src_name)}", 200, extra_rx
                    ),
                    "inputs": [safe_src],
                    "code": _redact_evidence_text(f"# Extend-HQ Office Inspect on {src_name}", 500, extra_rx),
                    "stdout": _redact_evidence_text(
                        f"Inspected {posixpath.basename(src_name)} ({len(data)} bytes)", 500, extra_rx
                    ),
                    "exit_code": 0,
                }
                return await out(
                    core,
                    call,
                    held,
                    labels,
                    {**result_obj, "source": src_name},
                    object_ref=f"office:inspect:{_name(src_name, None)}",
                    evidence=ev,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except (SessionBusy, FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="office_inspect",
        description=(
            "Inspect a Word (.docx/.doc/.odt), Excel (.xlsx/.xlsm/.xlsb/.xls/.csv), or PowerPoint "
            "(.pptx/.potx/.ppt/.odp/.odg) file using Extend-HQ's Rust processors (extend-pages, duke-sheets, "
            "extend-slides). Returns structured blocks/sheets/slides, evaluated Excel formulas, comments, "
            "tracked revisions, citation sourceRefs, and for PowerPoint files `template_info` (slide dimensions, "
            "corporate theme colors & fonts, named Slide Layouts with placeholders/roles, styling mode, and sample slides). "
            "Pass `template_only=True` on large PowerPoint templates to return full `template_info` without slide text blocks."
        ),
    )
    async def office_inspect(
        path: str | None = None,
        artifact_id: str | None = None,
        sheet_name: str | None = None,
        include_revisions: bool = True,
        include_notes: bool = True,
        export_html: bool = False,
        table_format: Literal["html", "markdown", "csv"] = "markdown",
        template_only: bool = False,
    ) -> CallToolResult:
        return await _run_office_read(
            "office_inspect",
            "inspect",
            path=path,
            artifact_id=artifact_id,
            action_label="office inspect",
            worker_params={
                "sheet_name": sheet_name,
                "include_revisions": include_revisions,
                "include_notes": include_notes,
                "export_html": export_html,
                "table_format": table_format,
                "template_only": template_only,
            },
            with_evidence=True,
        )

    @server.tool(
        name="office_preview_slides",
        description=(
            "Render approximate offline PNG/JPEG slide previews of a PowerPoint (.pptx/.potx) deck AND run automated "
            "geometric/visual QA (checking text overflow, title/body/table overlap, edge clipping, WCAG contrast, "
            "invisible accents, and table cramping). Previews are an offline raster approximation (useful for spotting "
            "layout, spacing, clipping, and color issues; font substitution, rotation, picture backgrounds, and native "
            "XML charts are approximate). Call this after `office_create(format='pptx')` or `office_mutate` to inspect "
            "your slides before delivering. Renders up to 6 slides per call; pass 0-based `slides` (e.g. `[6, 7, 8]`) "
            "to inspect remaining slides in longer decks."
        ),
    )
    async def office_preview_slides(
        path: str | None = None,
        artifact_id: str | None = None,
        slides: list[int] | None = None,
        include_qa: bool = True,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_preview_slides")
            async with sessions.use(call, "office_preview_slides") as held:
                data, src_name, pre_labels, art = await _load_office_input(
                    core, backend, artifacts, sessions, call, held, path, artifact_id, taint_now=False
                )
                gate_args: dict[str, Any] = {"name": src_name, "bytes": len(data)}
                if artifact_id:
                    gate_args["artifact_id"] = artifact_id
                else:
                    gate_args["path"] = src_name
                gated = await _check_gate(
                    core,
                    call,
                    "sandbox.office_preview_slides",
                    gate_args,
                    pre_labels,
                    action_label="office preview slides",
                )
                if gated is not None:
                    return gated

                await sessions.taint(call, held, art["label_ids"] if art else None)
                if art and artifact_id:
                    await sessions.record_input(
                        held, artifact_id, str(art["name"]), str(art["name"]), list(art["label_ids"])
                    )
                labels = await sessions.sync_reads(call, held)
                norm_slides: list[int] | None = None
                if slides is not None:
                    norm_slides = []
                    for s_i in slides[:12]:
                        if isinstance(s_i, bool) or not isinstance(s_i, int):
                            return await labeled_error(
                                core, call, labels, "slides must be a list of 0-based integer slide indices"
                            )
                        if s_i < 0:
                            return await labeled_error(
                                core, call, labels, "slides indices must be non-negative"
                            )
                        norm_slides.append(s_i)
                try:
                    await _run_in_fresh_thread(validate_office_input_bounds, data)
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "preview_slides",
                        data=data,
                        params={
                            "filename": src_name,
                            "slides": norm_slides,
                            "max_slides": 6,
                            "width_px": 1200,
                            "include_qa": bool(include_qa),
                        },
                    )
                    res_obj = worker_res.get("result")
                except (ValueError, OfficeWorkerError) as exc:
                    return await labeled_error(core, call, labels, f"office preview slides failed: {exc}")
                if not isinstance(res_obj, dict):
                    return await labeled_error(
                        core,
                        call,
                        labels,
                        "office preview slides failed: preview worker returned invalid payload",
                    )

                img_blocks: list[ImageContent] = []
                rendered_meta: list[dict[str, Any]] = []
                dropped_slides: list[dict[str, Any]] = []
                preview_warnings: list[str] = []
                total_img_bytes = 0
                for raw_im in (res_obj.get("images") or [])[:6]:
                    if not isinstance(raw_im, dict):
                        continue
                    s_idx = (
                        int(raw_im.get("slide_index", 0)) if isinstance(raw_im.get("slide_index"), int) else 0
                    )
                    mime = str(raw_im.get("mime_type") or "")
                    b64_s = raw_im.get("data_b64")
                    if mime not in ("image/png", "image/jpeg") or not isinstance(b64_s, str) or not b64_s:
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_image_payload"})
                        continue
                    if len(b64_s) > 450_000:
                        dropped_slides.append({"slide_index": s_idx, "reason": "image_exceeds_size_cap"})
                        continue
                    try:
                        raw_bytes = base64.b64decode(b64_s, validate=True)
                    except ValueError:
                        log.debug("dropping invalid base64 preview image")
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_base64"})
                        continue
                    if mime == "image/png" and not raw_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_png_magic"})
                        continue
                    if mime == "image/jpeg" and not raw_bytes.startswith(b"\xff\xd8\xff"):
                        dropped_slides.append({"slide_index": s_idx, "reason": "invalid_jpeg_magic"})
                        continue
                    if total_img_bytes + len(raw_bytes) > 1_800_000:
                        dropped_slides.append({"slide_index": s_idx, "reason": "aggregate_preview_cap"})
                        continue
                    total_img_bytes += len(raw_bytes)
                    img_blocks.append(ImageContent(type="image", data=b64_s, mimeType=mime))
                    rendered_meta.append(
                        {
                            "slide_index": s_idx,
                            "slide_number": s_idx + 1,
                            "width_px": int(raw_im.get("width_px", 0))
                            if isinstance(raw_im.get("width_px"), int)
                            else 0,
                            "height_px": int(raw_im.get("height_px", 0))
                            if isinstance(raw_im.get("height_px"), int)
                            else 0,
                            "mime_type": mime,
                            "bytes": len(raw_bytes),
                        }
                    )
                if dropped_slides:
                    preview_warnings.append(
                        f"{len(dropped_slides)} slide preview image(s) omitted due to size or validation limits; inspect `qa` or request individual slide indices."
                    )

                raw_sz = res_obj.get("slide_size") if isinstance(res_obj.get("slide_size"), dict) else {}
                summary_payload: dict[str, Any] = {
                    "source": src_name,
                    "slide_count": int(res_obj.get("slide_count", 0))
                    if isinstance(res_obj.get("slide_count"), int)
                    else len(rendered_meta),
                    "rendered_slides": rendered_meta,
                    **({"dropped_slides": dropped_slides} if dropped_slides else {}),
                    **({"warnings": preview_warnings} if preview_warnings else {}),
                    "slide_size": {
                        "width_emu": int(raw_sz.get("width_emu", 0))
                        if isinstance(raw_sz.get("width_emu"), int)
                        else 0,
                        "height_emu": int(raw_sz.get("height_emu", 0))
                        if isinstance(raw_sz.get("height_emu"), int)
                        else 0,
                        "aspect": str(raw_sz.get("aspect") or "")[:32],
                    },
                }
                qa_clean = _sanitize_qa_report(res_obj.get("qa"))
                if qa_clean is not None:
                    summary_payload["qa"] = qa_clean

                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "office_preview_slides",
                    {
                        "source": src_name,
                        "rendered": len(img_blocks),
                        "qa_score": qa_clean["score"] if qa_clean else None,
                    },
                    root_task_id=call.claims.root_task,
                )
                base_res = await out(
                    core,
                    call,
                    held,
                    labels,
                    summary_payload,
                    object_ref=f"office:preview:{_name(src_name, None)}",
                )
                return CallToolResult(
                    content=[*base_res.content, *img_blocks],
                    isError=base_res.is_error,
                    _meta=base_res.meta,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except (SessionBusy, FileNotFoundError, ValueError) as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="office_export_html",
        description=(
            "Extract clean HTML, Markdown, or CSV content from a Word (.docx/.doc/.odt), PowerPoint "
            "(.pptx/.ppt/.odp), or Excel (.xlsx/.xlsb/.xls/.csv) file via Extend-HQ's processors."
        ),
    )
    async def office_export_html(
        path: str | None = None,
        artifact_id: str | None = None,
        table_format: Literal["html", "markdown", "csv"] = "markdown",
        include_revisions: bool = False,
        include_notes: bool = True,
        sheet_name: str | None = None,
    ) -> CallToolResult:
        return await _run_office_read(
            "office_export_html",
            "export_content",
            path=path,
            artifact_id=artifact_id,
            action_label="office export",
            worker_params={
                "table_format": table_format,
                "include_revisions": include_revisions,
                "include_notes": include_notes,
                "sheet_name": sheet_name,
            },
            event_detail={"table_format": table_format},
        )
