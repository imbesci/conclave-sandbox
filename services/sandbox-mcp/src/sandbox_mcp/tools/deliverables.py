from __future__ import annotations

import asyncio
import hashlib
import json
from dataclasses import dataclass
from typing import Any, Literal

from conclave_mcp_kit import refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import SandboxPathError, safe_user_path
from sandbox_mcp.deliverables.pdf_memo import build_ic_memo_pdf
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.tools.deck_assets import DeckAssets, DeckRequest
from sandbox_mcp.tools.loading import _name
from sandbox_mcp.tools.office_run import MadeFile, OfficeRun, OfficeServices, answer_or_stop
from sandbox_mcp.tools.office_saving import _finalize_office_output


@dataclass(frozen=True)
class _DeliverableRequest:
    fmt: str
    title: str
    subtitle: str
    template: str
    tables: list[dict[str, Any]] | None
    assumptions: list[dict[str, Any]] | None
    deck: DeckRequest
    skip_cover: bool
    include_provenance_slide: bool
    filename: str | None

    def as_scanned_text(self) -> bytes:
        return json.dumps(
            {
                "title": self.title,
                "subtitle": self.subtitle,
                "sections": self.deck.sections or [],
                "tables": self.tables or [],
                "assumptions": self.assumptions or [],
                "theme": self.deck.theme,
                "brand": self.deck.brand or {},
            },
            default=str,
        ).encode("utf-8", errors="replace")

    def file_name(self) -> str:
        default_name = f"{_name(self.title.lower().replace(' ', '-'), None)}.{self.fmt}"
        fname = _name(self.filename or default_name, None)
        return fname if fname.lower().endswith(f".{self.fmt}") else f"{fname}.{self.fmt}"

    def worker_params(self, extras: dict[str, Any]) -> dict[str, Any]:
        params: dict[str, Any] = {"format": self.fmt, "title": self.title, "subtitle": self.subtitle}
        if self.fmt == "docx":
            params.update(sections=self.deck.sections, tables=self.tables, template="ic_memo_docx")
        elif self.fmt == "xlsx":
            params.update(tables=self.tables, assumptions=self.assumptions, template="financial_model_xlsx")
        else:
            params.update(
                sections=self.deck.sections,
                tables=self.tables,
                template="ic_memo_pptx",
                theme=self.deck.theme,
                skip_cover=self.skip_cover,
                include_provenance_slide=self.include_provenance_slide,
                **extras,
            )
        return params


async def _render(run: OfficeRun, request: _DeliverableRequest) -> CallToolResult:
    fmt = request.fmt
    if fmt not in ("docx", "xlsx", "pptx", "pdf"):
        return text_result("unsupported deliverable format; choose docx, xlsx, pptx, or pdf", is_error=True)

    await run.load_export_rules()
    raw_blob = request.as_scanned_text()
    raw_blocked = await asyncio.to_thread(_scan_export_normalized, raw_blob, extra_regex=run.extra_rx)
    if raw_blocked:
        return text_result(raw_blocked, is_error=True)

    fname = request.file_name()
    assets = DeckAssets(run, request.deck)
    if fmt == "pptx":
        await assets.load()
    await assets.record_reads()
    await run.settle_reads()

    def snapshot_key(digests: list[str]) -> str:
        return (
            f"render_deliverable:{fname}:{fmt}:{request.template}:{request.skip_cover}:"
            f"{request.include_provenance_slide}:{hashlib.sha256(raw_blob).hexdigest()}:{','.join(digests)}"
        )

    async def make(prov: DeliverableProvenance) -> MadeFile:
        if fmt == "pdf":
            return await _make_pdf(request, prov)
        return await run.run_worker(
            "create",
            request.worker_params(assets.extras),
            prov,
            original_bytes=assets.template_bytes,
            fmt=fmt,
        )

    made = await assets.make(snapshot_key, make)
    return await _save_deliverable(run, request, assets, made, fname)


async def _make_pdf(request: _DeliverableRequest, prov: DeliverableProvenance) -> MadeFile:
    data = await asyncio.to_thread(
        build_ic_memo_pdf,
        title=request.title,
        subtitle=request.subtitle,
        sections=request.deck.sections,
        tables=request.tables,
        provenance=prov,
    )
    return MadeFile(data, "pdf", {}, None, prov)


async def _save_deliverable(
    run: OfficeRun, request: _DeliverableRequest, assets: DeckAssets, made: MadeFile, fname: str
) -> CallToolResult:
    fmt, template = request.fmt, request.template
    template_artifact_id = request.deck.template_artifact_id
    pack = assets.pack_summary
    return await _finalize_office_output(
        run,
        made,
        tool_name="render_deliverable",
        action_label="deliverable",
        dest=safe_user_path(f"deliverables/{fname}"),
        fname=fname,
        gate_args={
            "path": f"deliverables/{fname}",
            "name": fname,
            "format": fmt,
            "template": template,
            "export_artifact": True,
            **({"template_artifact_id": template_artifact_id} if template_artifact_id else {}),
            **({"slide_pack": str(pack["slug"])} if pack else {}),
        },
        export_artifact=True,
        artifact_title=request.title or fname,
        parent_artifact_id=None,
        event_detail={
            "name": fname,
            "template": template,
            **({"slide_pack_slug": pack["slug"]} if pack else {}),
        },
        ev_title=f"Deliverable {fname} ({fmt.upper()})",
        ev_code=f"# Conclave Deliverable Generator ({template} -> {fname})\n# Embedded watermark: {made.prov.watermark}",
        ev_stdout_prefix=f"Generated {fname}",
        ev_inputs_prefix=assets.input_names or None,
        ev_extra={"template": template},
        payload_extra={**made.meta, **({"slide_pack_used": pack} if pack else {})},
        object_ref=f"deliverable:{fname}",
        pre_scanned=(fmt != "pdf"),
    )


def add_deliverables_tools(server, services: OfficeServices, guard) -> None:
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
        request = _DeliverableRequest(
            fmt=format.lower().strip(),
            title=title,
            subtitle=subtitle,
            template=template,
            tables=tables,
            assumptions=assumptions,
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
            filename=filename,
        )
        try:
            call = await guard.check("render_deliverable")
            async with services.sessions.use(call, "render_deliverable") as held:
                run = OfficeRun(services, call, held, failed="deliverable render failed")
                return await answer_or_stop(lambda: _render(run, request))
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
