from __future__ import annotations

import asyncio
import hashlib
import json
import logging
from typing import Any, Literal

from conclave_mcp_kit import ArtifactStore, CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend, SandboxPathError, safe_user_path
from sandbox_mcp.deliverables.pdf_memo import build_ic_memo_pdf
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office_worker.in_sandbox import run_office_in_executor
from sandbox_mcp.office_worker.limits import OfficeWorkerError
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.settings import SERVER
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.brand_assets import _resolve_pptx_brand_assets
from sandbox_mcp.tools.loading import _name
from sandbox_mcp.tools.office_assets import _AssetLoadError
from sandbox_mcp.tools.office_saving import _finalize_office_output
from sandbox_mcp.tools.provenance import _provenance_for, _task_created_iso
from sandbox_mcp.tools.results import labeled_error
from sandbox_mcp.tools.slide_pack_files import _resolve_slide_pack_for_call
from sandbox_mcp.tools.worker_results import _verify_and_scan_office_output, _whitelist_worker_meta

log = logging.getLogger("conclave.sandbox.server")


def add_deliverables_tools(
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
        name="render_deliverable",
        description=(
            "Generate a board-ready deliverable (.docx Word memo via extend-pages, .xlsx financial model with live "
            "evaluated Excel formulas via DukeSheets, corporate-branded .pptx IC deck with template inheritance, Brand Kits, "
            "vector icons, logos, KPI cards, high-DPI charts, styled tables & callouts via extend-slides, or .pdf IC memo) "
            "carrying embedded Conclave provenance, and export it as an artifact.\n"
            "For XLSX `tables`: `{name?, columns: [...], rows: [[...]], total_row?: bool}`; `total_row` (off by default) adds a "
            "Total row. Give percentages as fractions (0.25) under a header with '%'.\n"
            "For PPTX, pass `template_artifact_id`/`template_path` (corporate `.pptx`/`.potx`), `theme` (preset or Brand Kit dict), "
            "`brand` (colors, fonts, logos, footer), and `sections`: `{heading, kicker?, subtitle?, layout?, clone_slide?, metrics?, "
            "chart?, table?, columns?, icon_items?, steps?, image?, bullets?, text?, callout?, notes?}`."
        ),
    )
    async def render_deliverable(
        format: Literal["docx", "xlsx", "pptx", "pdf"],
        title: str,
        subtitle: str = "",
        template: Literal["financial_model", "ic_memo"] = "financial_model",
        sections: list[dict[str, Any]] | None = None,
        tables: list[dict[str, Any]] | None = None,
        assumptions: list[dict[str, Any]] | None = None,
        theme: str | dict[str, Any] = "institutional",
        brand: dict[str, Any] | None = None,
        template_path: str | None = None,
        template_artifact_id: str | None = None,
        slide_pack: str | None = None,
        use_default_slide_pack: bool = True,
        skip_cover: bool = False,
        include_provenance_slide: bool = False,
        filename: str | None = None,
    ) -> CallToolResult:
        try:
            call = await guard.check("render_deliverable")
            async with sessions.use(call, "render_deliverable") as held:
                fmt = format.lower().strip()
                if fmt not in ("docx", "xlsx", "pptx", "pdf"):
                    return text_result(
                        "unsupported deliverable format; choose docx, xlsx, pptx, or pdf", is_error=True
                    )

                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                raw_input_blob = json.dumps(
                    {
                        "title": title,
                        "subtitle": subtitle,
                        "sections": sections or [],
                        "tables": tables or [],
                        "assumptions": assumptions or [],
                        "theme": theme,
                        "brand": brand or {},
                    },
                    default=str,
                ).encode("utf-8", errors="replace")
                raw_blocked = await asyncio.to_thread(
                    _scan_export_normalized, raw_input_blob, extra_regex=extra_rx
                )
                if raw_blocked:
                    return text_result(raw_blocked, is_error=True)

                default_name = f"{_name(title.lower().replace(' ', '-'), None)}.{fmt}"
                fname = _name(filename or default_name, None)
                if not fname.lower().endswith(f".{fmt}"):
                    fname = f"{fname}.{fmt}"

                pptx_extras: dict[str, Any] = {}
                template_bytes: bytes | None = None
                extra_asset_labels: list[int] = []
                asset_art_inputs: list[tuple[str, dict]] = []
                asset_input_names: list[str] = []
                asset_digests: list[str] = []
                resolved_slide_pack: dict[str, Any] | None = None
                is_auto_default_pack = False
                auto_pack_warnings: list[str] = []
                if fmt == "pptx":
                    clean_pack_ref = (slide_pack or "").strip()
                    explicit_opt_out = clean_pack_ref.lower() in ("none", "off", "false")
                    if clean_pack_ref and not explicit_opt_out:
                        if template_path or template_artifact_id:
                            return text_result(
                                "deliverable render failed: specify either slide_pack or template_path/template_artifact_id, not both",
                                is_error=True,
                            )
                        try:
                            resolved_slide_pack = await _resolve_slide_pack_for_call(
                                core, call, ref=clean_pack_ref
                            )
                        except ValueError as exc:
                            return text_result(f"deliverable render failed: {exc}", is_error=True)
                        if resolved_slide_pack is None:
                            return text_result(
                                "deliverable render failed: that corporate slide pack isn't available here",
                                is_error=True,
                            )
                    elif (
                        not template_path
                        and not template_artifact_id
                        and use_default_slide_pack
                        and not explicit_opt_out
                        and isinstance(theme, str)
                        and theme.strip().lower() == "institutional"
                        and not (isinstance(brand, dict) and brand.get("colors"))
                    ):
                        try:
                            resolved_slide_pack = await _resolve_slide_pack_for_call(core, call, ref=None)
                            is_auto_default_pack = resolved_slide_pack is not None
                        except ValueError:
                            log.warning(
                                "default corporate slide pack lookup failed in render_deliverable; falling back"
                            )
                            resolved_slide_pack = None
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be resolved; used built-in theme"
                            )

                    try:
                        (
                            pptx_extras,
                            template_bytes,
                            extra_asset_labels,
                            asset_art_inputs,
                            asset_input_names,
                            asset_digests,
                        ) = await _resolve_pptx_brand_assets(
                            core,
                            backend,
                            artifacts,
                            call,
                            held,
                            template_path=template_path,
                            template_artifact_id=template_artifact_id,
                            brand=brand,
                            sections=sections,
                            slide_pack_rec=resolved_slide_pack,
                        )
                    except (_AssetLoadError, FileNotFoundError, OSError, ValueError) as exc:
                        if is_auto_default_pack and resolved_slide_pack is not None:
                            log.warning(
                                "default corporate slide pack %s failed asset loading in render_deliverable; falling back",
                                resolved_slide_pack.get("pack_id"),
                            )
                            resolved_slide_pack = None
                            is_auto_default_pack = False
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be loaded and was skipped; used built-in theme"
                            )
                            try:
                                (
                                    pptx_extras,
                                    template_bytes,
                                    extra_asset_labels,
                                    asset_art_inputs,
                                    asset_input_names,
                                    asset_digests,
                                ) = await _resolve_pptx_brand_assets(
                                    core,
                                    backend,
                                    artifacts,
                                    call,
                                    held,
                                    template_path=None,
                                    template_artifact_id=None,
                                    brand=brand,
                                    sections=sections,
                                    slide_pack_rec=None,
                                )
                            except _AssetLoadError as exc2:
                                await sessions.taint(call, held, exc2.labels or None)
                                for art_id_in, art_rec in exc2.art_inputs:
                                    await sessions.record_input(
                                        held,
                                        art_id_in,
                                        str(art_rec["name"]),
                                        str(art_rec["name"]),
                                        list(art_rec["label_ids"]),
                                    )
                                err_labels = await sessions.sync_reads(call, held)
                                return await labeled_error(
                                    core, call, err_labels, f"deliverable render failed: {exc2}"
                                )
                            except (FileNotFoundError, ValueError) as exc2:
                                return text_result(f"deliverable render failed: {exc2}", is_error=True)
                        elif isinstance(exc, _AssetLoadError):
                            await sessions.taint(call, held, exc.labels or None)
                            for art_id_in, art_rec in exc.art_inputs:
                                await sessions.record_input(
                                    held,
                                    art_id_in,
                                    str(art_rec["name"]),
                                    str(art_rec["name"]),
                                    list(art_rec["label_ids"]),
                                )
                            err_labels = await sessions.sync_reads(call, held)
                            return await labeled_error(
                                core, call, err_labels, f"deliverable render failed: {exc}"
                            )
                        elif isinstance(exc, OSError) and (exc.errno is not None or exc.filename is not None):
                            return text_result(
                                "deliverable render failed: attached asset could not be read", is_error=True
                            )
                        else:
                            return text_result(f"deliverable render failed: {exc}", is_error=True)

                async def _build_bytes(
                    prov_obj: DeliverableProvenance,
                    extras_override: dict[str, Any] | None = None,
                    orig_tpl_override: bytes | None = None,
                    use_orig_override: bool = False,
                ) -> tuple[bytes, dict[str, Any], str | None]:
                    if fmt == "pdf":
                        pdf_b = await asyncio.to_thread(
                            build_ic_memo_pdf,
                            title=title,
                            subtitle=subtitle,
                            sections=sections,
                            tables=tables,
                            provenance=prov_obj,
                        )
                        return pdf_b, {}, None
                    w_params: dict[str, Any] = {"format": fmt, "title": title, "subtitle": subtitle}
                    if fmt == "docx":
                        w_params.update({"sections": sections, "tables": tables, "template": "ic_memo_docx"})
                    elif fmt == "xlsx":
                        w_params.update(
                            {"tables": tables, "assumptions": assumptions, "template": "financial_model_xlsx"}
                        )
                    else:
                        w_params.update(
                            {
                                "sections": sections,
                                "tables": tables,
                                "template": "ic_memo_pptx",
                                "theme": theme,
                                "skip_cover": skip_cover,
                                "include_provenance_slide": include_provenance_slide,
                                **(extras_override if extras_override is not None else pptx_extras),
                            }
                        )
                    res = await run_office_in_executor(
                        backend, held.handle, "create", params=w_params, provenance=prov_obj
                    )
                    out_b: bytes = res["data"]
                    out_meta: dict[str, Any] = _whitelist_worker_meta(res.get("meta"))
                    blk = await _run_in_fresh_thread(
                        _verify_and_scan_office_output,
                        out_b,
                        original_bytes=orig_tpl_override if use_orig_override else template_bytes,
                        fmt=fmt,
                        expected_provenance=prov_obj,
                        extra_regex=extra_rx,
                    )
                    return out_b, out_meta, blk

                await sessions.taint(call, held, extra_asset_labels or None)
                for art_id_in, art_rec in asset_art_inputs:
                    await sessions.record_input(
                        held,
                        art_id_in,
                        str(art_rec["name"]),
                        str(art_rec["name"]),
                        list(art_rec["label_ids"]),
                    )
                if resolved_slide_pack is not None:
                    pack_labels_rec = sorted({int(x) for x in (resolved_slide_pack.get("label_ids") or [])})
                    if pack_labels_rec:
                        await core.record_reads(
                            call.claims.task_id,
                            SERVER,
                            [
                                {
                                    "label_id": lid,
                                    "object_ref": f"slide_pack:{resolved_slide_pack.get('pack_id')}@v{resolved_slide_pack.get('version', 1)}",
                                }
                                for lid in pack_labels_rec
                            ],
                        )
                labels = await sessions.sync_reads(call, held)
                created_iso = await _task_created_iso(core, _task_created_cache, call)
                snap_key = (
                    f"render_deliverable:{fname}:{fmt}:{template}:{skip_cover}:{include_provenance_slide}:"
                    f"{hashlib.sha256(raw_input_blob).hexdigest()}:{','.join(asset_digests)}"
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
                render_meta: dict[str, Any] = {}
                dlp_blocked_rd: str | None = None
                try:
                    data, render_meta, dlp_blocked_rd = await _build_bytes(prov)
                except (ValueError, OfficeWorkerError) as exc:
                    if is_auto_default_pack and fmt == "pptx" and resolved_slide_pack is not None:
                        log.warning(
                            "default corporate slide pack %s failed rendering in render_deliverable; falling back",
                            resolved_slide_pack.get("pack_id"),
                        )
                        resolved_slide_pack = None
                        is_auto_default_pack = False
                        template_bytes = None
                        if "exceeds maximum Office package size" in str(exc):
                            auto_pack_warnings.append(
                                "default corporate slide pack combined with attached images exceeded the 10 MB presentation size limit; used built-in theme"
                            )
                        else:
                            auto_pack_warnings.append(
                                "default corporate slide pack could not be applied and was skipped; used built-in theme"
                            )
                        try:
                            (
                                fb_extras,
                                _,
                                _,
                                _,
                                asset_input_names,
                                fb_digests,
                            ) = await _resolve_pptx_brand_assets(
                                core,
                                backend,
                                artifacts,
                                call,
                                held,
                                template_path=None,
                                template_artifact_id=None,
                                brand=brand,
                                sections=sections,
                                slide_pack_rec=None,
                            )
                            fb_snap = (
                                f"render_deliverable:{fname}:{fmt}:{template}:{skip_cover}:{include_provenance_slide}:"
                                f"{hashlib.sha256(raw_input_blob).hexdigest()}:{','.join(fb_digests)}"
                            )
                            prov, cited = await _provenance_for(
                                core,
                                store,
                                _mem_source_snapshots,
                                call,
                                created_iso=created_iso,
                                include_sources=True,
                                snapshot_key=fb_snap,
                            )
                            data, render_meta, dlp_blocked_rd = await _build_bytes(
                                prov,
                                extras_override=fb_extras,
                                orig_tpl_override=None,
                                use_orig_override=True,
                            )
                        except (
                            ValueError,
                            OfficeWorkerError,
                            _AssetLoadError,
                            FileNotFoundError,
                            OSError,
                        ) as exc2:
                            return await labeled_error(
                                core, call, labels, f"deliverable render failed: {exc2}"
                            )
                    else:
                        return await labeled_error(core, call, labels, f"deliverable render failed: {exc}")
                if dlp_blocked_rd:
                    return await labeled_error(core, call, labels, dlp_blocked_rd)

                if auto_pack_warnings:
                    existing_rw = list(render_meta.get("warnings") or [])
                    for aw in auto_pack_warnings:
                        if aw not in existing_rw:
                            existing_rw.append(aw)
                    render_meta["warnings"] = existing_rw[:50]

                slide_pack_summary_rd = (
                    {
                        "pack_id": resolved_slide_pack.get("pack_id"),
                        "slug": resolved_slide_pack.get("slug"),
                        "name": resolved_slide_pack.get("name"),
                        "scope": resolved_slide_pack.get("scope"),
                        "version": int(resolved_slide_pack.get("version") or 1),
                    }
                    if resolved_slide_pack is not None
                    else None
                )
                dest_rel = safe_user_path(f"deliverables/{fname}")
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
                    tool_name="render_deliverable",
                    action_label="deliverable",
                    data=data,
                    fmt=fmt,
                    dest=dest_rel,
                    fname=fname,
                    extra_rx=extra_rx,
                    created_iso=created_iso,
                    prov=prov,
                    gate_args={
                        "path": f"deliverables/{fname}",
                        "name": fname,
                        "format": fmt,
                        "template": template,
                        "export_artifact": True,
                        **({"template_artifact_id": template_artifact_id} if template_artifact_id else {}),
                        **(
                            {"slide_pack": str(slide_pack_summary_rd["slug"])}
                            if slide_pack_summary_rd
                            else {}
                        ),
                    },
                    export_artifact=True,
                    artifact_title=title or fname,
                    parent_artifact_id=None,
                    event_detail={
                        "name": fname,
                        "template": template,
                        **(
                            {"slide_pack_slug": slide_pack_summary_rd["slug"]}
                            if slide_pack_summary_rd
                            else {}
                        ),
                    },
                    ev_title=f"Deliverable {fname} ({fmt.upper()})",
                    ev_code=f"# Conclave Deliverable Generator ({template} -> {fname})\n# Embedded watermark: {prov.watermark}",
                    ev_stdout_prefix=f"Generated {fname}",
                    ev_inputs_prefix=asset_input_names or None,
                    ev_extra={"template": template},
                    payload_extra={
                        **render_meta,
                        **({"slide_pack_used": slide_pack_summary_rd} if slide_pack_summary_rd else {}),
                    },
                    object_ref=f"deliverable:{fname}",
                    cited=cited,
                    pre_scanned=(fmt != "pdf"),
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
