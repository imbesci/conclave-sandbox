from __future__ import annotations

import asyncio
import hashlib
import json
from dataclasses import dataclass
from typing import Any, Literal

from conclave_mcp_kit import refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import SandboxPathError, safe_user_path
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.tools.deck_assets import DeckAssets, DeckRequest
from sandbox_mcp.tools.loading import _name
from sandbox_mcp.tools.office_run import MadeFile, OfficeRun, OfficeServices, answer_or_stop
from sandbox_mcp.tools.office_saving import _finalize_office_output


@dataclass(frozen=True)
class _CreateRequest:
    fmt: str
    path: str
    title: str
    subtitle: str
    tables: list[dict[str, Any]] | None
    assumptions: list[dict[str, Any]] | None
    sheets: list[dict[str, Any]] | None
    comments: list[dict[str, Any]] | None
    deck: DeckRequest
    skip_cover: bool
    include_provenance_slide: bool
    export_artifact: bool
    artifact_name: str | None

    def as_scanned_text(self) -> bytes:
        return json.dumps(
            {
                "title": self.title,
                "subtitle": self.subtitle,
                "sections": self.deck.sections or [],
                "tables": self.tables or [],
                "assumptions": self.assumptions or [],
                "sheets": self.sheets or [],
                "comments": self.comments or [],
                "theme": self.deck.theme,
                "brand": self.deck.brand or {},
            },
            default=str,
        ).encode("utf-8", errors="replace")

    def worker_params(self, extras: dict[str, Any]) -> dict[str, Any]:
        params: dict[str, Any] = {
            "format": self.fmt,
            "title": self.title,
            "subtitle": self.subtitle,
            "template": f"office_create_{self.fmt}",
        }
        if self.fmt == "xlsx":
            params.update(tables=self.tables, assumptions=self.assumptions, sheets=self.sheets)
        elif self.fmt == "docx":
            params.update(sections=self.deck.sections, tables=self.tables, comments=self.comments)
        else:
            params.update(
                sections=self.deck.sections,
                tables=self.tables,
                theme=self.deck.theme,
                skip_cover=self.skip_cover,
                include_provenance_slide=self.include_provenance_slide,
                **extras,
            )
        return params


async def _create(run: OfficeRun, request: _CreateRequest) -> CallToolResult:
    fmt = request.fmt
    dest = safe_user_path(request.path)
    if fmt not in ("docx", "xlsx", "pptx"):
        return text_result("unsupported Office format; choose docx, xlsx, or pptx", is_error=True)
    if not dest.lower().endswith(f".{fmt}"):
        dest = f"{dest}.{fmt}"

    await run.load_export_rules()
    raw_blob = request.as_scanned_text()
    raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_blob, extra_regex=run.extra_rx)
    if raw_blocked:
        return text_result(raw_blocked, is_error=True)

    assets = DeckAssets(run, request.deck)
    if fmt == "pptx":
        await assets.load()
    await assets.record_reads()
    await run.settle_reads()

    def snapshot_key(digests: list[str]) -> str:
        return (
            f"office_create:{dest}:{hashlib.sha256(raw_blob).hexdigest()}:{fmt}:"
            f"{request.skip_cover}:{request.include_provenance_slide}:{','.join(digests)}"
        )

    async def make(prov) -> MadeFile:
        return await run.run_worker(
            "create",
            request.worker_params(assets.extras),
            prov,
            original_bytes=assets.template_bytes,
            fmt=fmt,
        )

    made = await assets.make(snapshot_key, make)
    return await _save_created_file(run, request, assets, made, dest)


async def _save_created_file(
    run: OfficeRun, request: _CreateRequest, assets: DeckAssets, made: MadeFile, dest: str
) -> CallToolResult:
    fmt = request.fmt
    fname = _name(dest, request.artifact_name)
    if not fname.lower().endswith(f".{fmt}"):
        fname = f"{fname}.{fmt}"
    gate_args: dict[str, Any] = {
        "path": dest,
        "name": fname,
        "format": fmt,
        "export_artifact": bool(request.export_artifact),
    }
    pack = assets.pack_summary
    if request.deck.template_artifact_id:
        gate_args["template_artifact_id"] = request.deck.template_artifact_id
    elif request.deck.template_path:
        gate_args["template_path"] = request.deck.template_path
    elif pack is not None:
        gate_args["slide_pack"] = str(pack["slug"] or pack["pack_id"])
    processor = made.meta.get("processor")
    return await _finalize_office_output(
        run,
        made,
        tool_name="office_create",
        action_label="office creation",
        dest=dest,
        fname=fname,
        gate_args=gate_args,
        export_artifact=request.export_artifact,
        artifact_title=request.title or fname,
        parent_artifact_id=None,
        event_detail={
            "path": dest,
            **({"template_used": True} if assets.template_bytes is not None else {}),
            **({"slide_pack_slug": pack["slug"]} if pack else {}),
        },
        ev_title=f"Created {fname} ({processor})",
        ev_code=f"# Extend-HQ Office Create ({processor}) -> {dest}",
        ev_stdout_prefix=f"Created {dest}",
        ev_inputs_prefix=assets.input_names or None,
        ev_extra=None,
        payload_extra={**made.meta, "path": dest, **({"slide_pack_used": pack} if pack else {})},
        object_ref=f"office:create:{fname}",
    )


def add_creating_tools(server, services: OfficeServices, guard) -> None:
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
        request = _CreateRequest(
            fmt=format.lower().strip(),
            path=path,
            title=title,
            subtitle=subtitle,
            tables=tables,
            assumptions=assumptions,
            sheets=sheets,
            comments=comments,
            deck=DeckRequest(
                sections=sections,
                theme=theme,
                brand=brand,
                template_path=template_path,
                template_artifact_id=template_artifact_id,
                slide_pack=slide_pack,
                use_default_slide_pack=use_default_slide_pack,
            ),
            skip_cover=skip_cover,
            include_provenance_slide=include_provenance_slide,
            export_artifact=export_artifact,
            artifact_name=artifact_name,
        )
        try:
            call = await guard.check("office_create")
            async with services.sessions.use(call, "office_create") as held:
                run = OfficeRun(services, call, held, failed="office create failed")
                return await answer_or_stop(lambda: _create(run, request))
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
