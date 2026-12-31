from __future__ import annotations

import asyncio
import hashlib
import json
import logging
from typing import Any, Literal

from conclave_mcp_kit import ArtifactStore, CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend, SandboxPathError, safe_user_path
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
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


async def _report_asset_failure_for_create(
    core: CoreClient | None, sessions, call, held, exc
) -> CallToolResult:
    if isinstance(exc, _AssetLoadError):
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
        return await labeled_error(core, call, err_labels, f"office create failed: {exc}")
    elif isinstance(exc, OSError) and (exc.errno is not None or exc.filename is not None):
        return text_result("office create failed: attached asset could not be read", is_error=True)
    else:
        return text_result(f"office create failed: {exc}", is_error=True)


async def _report_second_asset_failure(core: CoreClient | None, sessions, call, held, exc2) -> CallToolResult:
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
    return await labeled_error(core, call, err_labels, f"office create failed: {exc2}")


async def _record_pack_labels(
    core: CoreClient | None, call, resolved_slide_pack: dict[str, Any] | None
) -> None:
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


def _continue_without_default_pack(
    resolved_slide_pack: dict[str, Any] | None, auto_pack_warnings: list[str], exc
):
    log.warning(
        "default corporate slide pack %s failed rendering; falling back to built-in theme",
        resolved_slide_pack.get("pack_id"),
    )
    resolved_slide_pack = None
    template_bytes = None
    if "exceeds maximum Office package size" in str(exc):
        auto_pack_warnings.append(
            "default corporate slide pack combined with attached images exceeded the 10 MB presentation size limit; used built-in theme"
        )
    else:
        auto_pack_warnings.append(
            "default corporate slide pack could not be applied and was skipped; used built-in theme"
        )
    return template_bytes, resolved_slide_pack


def _describe_created_file(
    template_path: str | None,
    template_artifact_id: str | None,
    export_artifact: bool,
    artifact_name: str | None,
    dest,
    fmt,
    resolved_slide_pack: dict[str, Any] | None,
):
    fname = _name(dest, artifact_name)
    if not fname.lower().endswith(f".{fmt}"):
        fname = f"{fname}.{fmt}"
    gate_args_create: dict[str, Any] = {
        "path": dest,
        "name": fname,
        "format": fmt,
        "export_artifact": bool(export_artifact),
    }
    if template_artifact_id:
        gate_args_create["template_artifact_id"] = template_artifact_id
    elif template_path:
        gate_args_create["template_path"] = template_path
    elif resolved_slide_pack is not None:
        gate_args_create["slide_pack"] = str(
            resolved_slide_pack.get("slug") or resolved_slide_pack.get("pack_id")
        )
    slide_pack_summary = (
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
    return fname, gate_args_create, slide_pack_summary


def add_creating_tools(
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
        name="office_create",
        description=(
            "Create an executive-grade Word (.docx), Excel (.xlsx with live evaluated formulas via DukeSheets), or "
            "corporate-branded PowerPoint (.pptx with corporate template inheritance, custom Brand Kits, vector icons, "
            "logos, images, KPI cards, high-DPI charts, styled tables, multi-column cards, icon grids, process timelines, "
            "callouts, and speaker notes) file using Extend-HQ processors, with embedded provenance and DLP scanning.\n"
            "For XLSX `tables`: `{name?, columns: [...], rows: [[...]], total_row?: bool}`; `total_row` (off by default) adds a "
            "Total row. Give percentages as fractions (0.25) under a header with '%'.\n"
            "For PPTX corporate templates & branding:\n"
            "- Approved corporate slide packs: if this workspace has a global/division/group/space default slide pack, "
            "`office_create(format='pptx')` automatically uses it (with its Slide Masters, layouts, theme, logos, fonts, "
            "and accessibility-labeled corporate icons!). Pass `slide_pack='<slug>'` to pick a specific approved variant "
            "(discover packs with `office_slide_packs`, inspect layouts & icons with `office_slide_pack_inspect`), or "
            "`slide_pack='none'` / `use_default_slide_pack=False` to opt out.\n"
            "- Or pass `template_artifact_id` or `template_path` (a corporate `.pptx` or `.potx` file uploaded to this room) "
            "to inherit its real Slide Master, named Slide Layouts, placeholders, slide dimensions, logos, theme colors, fonts, "
            "and harvested icons. Inspect the template first with `office_inspect(template_only=True)`.\n"
            "- Pass `theme` as a preset ('institutional', 'midnight', 'forest', 'executive_slate', 'burgundy', 'warm_sand', "
            "'cobalt_dark') OR a custom Brand Kit dict (`{primary, accent, bg?, is_dark?, heading_font?, body_font?, chart_palette?, ...}`), "
            "and/or `brand`: `{brand_name?, footer_text?, colors?: {...}, heading_font?, body_font?, logo_path?|logo_artifact_id?, "
            "logo_dark_path?|logo_dark_artifact_id?, logo_position?, logo_width_in?, font_paths?, font_artifact_ids?, "
            "use_theme_colors?, update_template_theme?: bool}` (set `update_template_theme: true` to also rewrite the template's "
            "`theme1.xml` color/font scheme).\n"
            "For PPTX, each item in `sections` is one slide and supports:\n"
            "- `heading` (str), optional `kicker`, `subtitle`, `layout` ('section' for divider, 'icon_grid', 'process', OR a template "
            "layout name/index/role like 'Two Content' or 'Title Only'), `notes` (speaker notes)\n"
            "- `clone_slide` (int, with template): clone a specific sample slide from the template intact, with optional "
            "`replacements` (`{find: replace}` or `[{find, replace, source_id?}]`), `shape_updates`, `table_updates`, and `image`\n"
            "- `metrics` (2-4 KPI cards): `{label, value, delta?, tone?: 'positive'|'negative'|'warning', icon?}`\n"
            "- `chart`: `{type: 'bar'|'horizontal_bar'|'grouped_bar'|'stacked_bar'|'line'|'area'|'donut'|'waterfall', "
            "title?, labels: [...], series: [{name, values: [...]}], value_prefix?, value_suffix?, totals?: [...]}` (auto-colored from brand/template)\n"
            "- `table`: `{columns: [...], rows: [[...]], total_row?: bool, footnote?: str}`\n"
            "- `columns` (2-3 cards): `{heading, icon?, bullets?: [...], text?, tone?}`\n"
            "- `icon_items` (or `items` with `icon`, 2-6 executive capability cards): `{icon, heading, text?, bullets?, tone?}`\n"
            "- `steps` (2-5 horizontal process/timeline stages): `{number?, date?, icon?, heading, text?, bullets?, tone?}`\n"
            "- `image`: `{path?|artifact_id?, caption?, position?: 'right'|'left'|'top'|'full', fit?: 'contain'|'cover'}`\n"
            "- `bullets` (supports `**Bold lead:** text`), `text`, `callout`: `{title?, text, tone?, icon?}`.\n"
            "Icons are offline vector shapes (e.g. dollar, trending_up, shield_check, users, building, globe, target, rocket, "
            "layers, lightbulb, clock, calendar, cpu, database, cloud, leaf, gavel, alert_triangle, check_circle — semantic aliases auto-resolve).\n"
            "Every created PPTX automatically returns a geometric/visual `qa` report (`score`, `passed`, `issues`); follow up with "
            "`office_preview_slides` to visually inspect rendered slide images and verify zero overlap or clipping."
        ),
    )
    async def office_create(
        format: Literal["docx", "xlsx", "pptx"],
        path: str,
        title: str,
        subtitle: str = "",
        sections: list[dict[str, Any]] | None = None,
        tables: list[dict[str, Any]] | None = None,
        assumptions: list[dict[str, Any]] | None = None,
        sheets: list[dict[str, Any]] | None = None,
        comments: list[dict[str, Any]] | None = None,
        theme: str | dict[str, Any] = "institutional",
        brand: dict[str, Any] | None = None,
        template_path: str | None = None,
        template_artifact_id: str | None = None,
        slide_pack: str | None = None,
        use_default_slide_pack: bool = True,
        skip_cover: bool = False,
        include_provenance_slide: bool = False,
        export_artifact: bool = True,
        artifact_name: str | None = None,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_create")
            async with sessions.use(call, "office_create") as held:
                dest = safe_user_path(path)
                fmt = format.lower().strip()
                if fmt not in ("docx", "xlsx", "pptx"):
                    return text_result("unsupported Office format; choose docx, xlsx, or pptx", is_error=True)
                if not dest.lower().endswith(f".{fmt}"):
                    dest = f"{dest}.{fmt}"

                rt_cfg = await core.runtime_config(max_age=2.0)
                extra_rx = str(rt_cfg.get("export_deny_regex") or "")
                raw_blob = json.dumps(
                    {
                        "title": title,
                        "subtitle": subtitle,
                        "sections": sections or [],
                        "tables": tables or [],
                        "assumptions": assumptions or [],
                        "sheets": sheets or [],
                        "comments": comments or [],
                        "theme": theme,
                        "brand": brand or {},
                    },
                    default=str,
                ).encode("utf-8", errors="replace")
                raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_blob, extra_regex=extra_rx)
                if raw_blocked:
                    return text_result(raw_blocked, is_error=True)

                template_bytes: bytes | None = None
                extra_asset_labels: list[int] = []
                asset_art_inputs: list[tuple[str, dict]] = []
                asset_input_names: list[str] = []
                asset_digests: list[str] = []
                resolved_slide_pack: dict[str, Any] | None = None
                is_auto_default_pack = False
                auto_pack_warnings: list[str] = []

                create_params: dict[str, Any] = {"format": fmt, "title": title, "subtitle": subtitle}
                if fmt == "xlsx":
                    create_params.update(
                        {
                            "tables": tables,
                            "assumptions": assumptions,
                            "sheets": sheets,
                            "template": "office_create_xlsx",
                        }
                    )
                elif fmt == "docx":
                    create_params.update(
                        {
                            "sections": sections,
                            "tables": tables,
                            "comments": comments,
                            "template": "office_create_docx",
                        }
                    )
                else:
                    clean_pack_ref = (slide_pack or "").strip()
                    explicit_opt_out = clean_pack_ref.lower() in ("none", "off", "false")
                    if clean_pack_ref and not explicit_opt_out:
                        if template_path or template_artifact_id:
                            return text_result(
                                "office create failed: specify either slide_pack or template_path/template_artifact_id, not both",
                                is_error=True,
                            )
                        try:
                            resolved_slide_pack = await _resolve_slide_pack_for_call(
                                core, call, ref=clean_pack_ref
                            )
                        except ValueError as exc:
                            return text_result(f"office create failed: {exc}", is_error=True)
                        if resolved_slide_pack is None:
                            return text_result(
                                "office create failed: that corporate slide pack isn't available here",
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
                                "default corporate slide pack lookup failed; falling back to built-in theme"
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
                                "default corporate slide pack %s failed asset loading; falling back to built-in theme",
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
                                return await _report_second_asset_failure(core, sessions, call, held, exc2)
                            except (FileNotFoundError, ValueError) as exc2:
                                return text_result(f"office create failed: {exc2}", is_error=True)
                        else:
                            return await _report_asset_failure_for_create(core, sessions, call, held, exc)
                    create_params.update(
                        {
                            "sections": sections,
                            "tables": tables,
                            "template": "office_create_pptx",
                            "theme": theme,
                            "skip_cover": skip_cover,
                            "include_provenance_slide": include_provenance_slide,
                            **pptx_extras,
                        }
                    )

                await sessions.taint(call, held, extra_asset_labels or None)
                for art_id_in, art_rec in asset_art_inputs:
                    await sessions.record_input(
                        held,
                        art_id_in,
                        str(art_rec["name"]),
                        str(art_rec["name"]),
                        list(art_rec["label_ids"]),
                    )
                await _record_pack_labels(core, call, resolved_slide_pack)
                labels = await sessions.sync_reads(call, held)
                created_iso = await _task_created_iso(core, _task_created_cache, call)
                snap_key = (
                    f"office_create:{dest}:{hashlib.sha256(raw_blob).hexdigest()}:{fmt}:"
                    f"{skip_cover}:{include_provenance_slide}:{','.join(asset_digests)}"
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
                dlp_blocked: str | None = None
                try:
                    worker_res = await run_office_in_executor(
                        backend,
                        held.handle,
                        "create",
                        params=dict(create_params),
                        provenance=prov,
                    )
                    data: bytes = worker_res["data"]
                    meta_info: dict[str, Any] = _whitelist_worker_meta(worker_res.get("meta"))
                    dlp_blocked = await _run_in_fresh_thread(
                        _verify_and_scan_office_output,
                        data,
                        original_bytes=template_bytes,
                        fmt=fmt,
                        expected_provenance=prov,
                        extra_regex=extra_rx,
                    )
                except (ValueError, OfficeWorkerError) as exc:
                    if is_auto_default_pack and fmt == "pptx" and resolved_slide_pack is not None:
                        template_bytes, resolved_slide_pack = _continue_without_default_pack(
                            resolved_slide_pack, auto_pack_warnings, exc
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
                            fb_params = {
                                "format": fmt,
                                "title": title,
                                "subtitle": subtitle,
                                "sections": sections,
                                "tables": tables,
                                "template": "office_create_pptx",
                                "theme": theme,
                                "skip_cover": skip_cover,
                                "include_provenance_slide": include_provenance_slide,
                                **fb_extras,
                            }
                            fb_snap = (
                                f"office_create:{dest}:{hashlib.sha256(raw_blob).hexdigest()}:{fmt}:"
                                f"{skip_cover}:{include_provenance_slide}:{','.join(fb_digests)}"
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
                            worker_res = await run_office_in_executor(
                                backend,
                                held.handle,
                                "create",
                                params=fb_params,
                                provenance=prov,
                            )
                            data = worker_res["data"]
                            meta_info = _whitelist_worker_meta(worker_res.get("meta"))
                            dlp_blocked = await _run_in_fresh_thread(
                                _verify_and_scan_office_output,
                                data,
                                original_bytes=None,
                                fmt=fmt,
                                expected_provenance=prov,
                                extra_regex=extra_rx,
                            )
                        except (
                            ValueError,
                            OfficeWorkerError,
                            _AssetLoadError,
                            FileNotFoundError,
                            OSError,
                        ) as exc2:
                            return await labeled_error(core, call, labels, f"office create failed: {exc2}")
                    else:
                        return await labeled_error(core, call, labels, f"office create failed: {exc}")
                if dlp_blocked:
                    return await labeled_error(core, call, labels, dlp_blocked)

                if auto_pack_warnings:
                    existing_w = list(meta_info.get("warnings") or [])
                    for aw in auto_pack_warnings:
                        if aw not in existing_w:
                            existing_w.append(aw)
                    meta_info["warnings"] = existing_w[:50]

                fname, gate_args_create, slide_pack_summary = _describe_created_file(
                    template_path,
                    template_artifact_id,
                    export_artifact,
                    artifact_name,
                    dest,
                    fmt,
                    resolved_slide_pack,
                )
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
                    tool_name="office_create",
                    action_label="office creation",
                    data=data,
                    fmt=fmt,
                    dest=dest,
                    fname=fname,
                    extra_rx=extra_rx,
                    created_iso=created_iso,
                    prov=prov,
                    gate_args=gate_args_create,
                    export_artifact=export_artifact,
                    artifact_title=title or fname,
                    parent_artifact_id=None,
                    event_detail={
                        "path": dest,
                        **({"template_used": True} if template_bytes is not None else {}),
                        **({"slide_pack_slug": slide_pack_summary["slug"]} if slide_pack_summary else {}),
                    },
                    ev_title=f"Created {fname} ({meta_info.get('processor')})",
                    ev_code=f"# Extend-HQ Office Create ({meta_info.get('processor')}) -> {dest}",
                    ev_stdout_prefix=f"Created {dest}",
                    ev_inputs_prefix=asset_input_names or None,
                    ev_extra=None,
                    payload_extra={
                        **meta_info,
                        "path": dest,
                        **({"slide_pack_used": slide_pack_summary} if slide_pack_summary else {}),
                    },
                    object_ref=f"office:create:{fname}",
                    cited=cited,
                    pre_scanned=True,
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
