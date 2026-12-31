from __future__ import annotations

import json
import re
from typing import Any

import httpx
from conclave_mcp_kit import ArtifactStore, CoreClient, labeled_result, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend
from sandbox_mcp.office.limits import MAX_INSPECT_JSON_BYTES
from sandbox_mcp.office_worker.in_sandbox import run_office_in_executor
from sandbox_mcp.office_worker.limits import OfficeWorkerError
from sandbox_mcp.pptx_templates.icon_search import search_harvested_icons
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.settings import MAX_PPTX_AUX_ASSETS_BYTES, SERVER
from sandbox_mcp.tools.office_files import _assert_uri_in_artifact_store
from sandbox_mcp.tools.results import labeled_error
from sandbox_mcp.tools.slide_pack_files import _resolve_slide_pack_for_call


def add_slide_packs_tools(
    server, core: CoreClient | None, backend: Backend | None, artifacts: ArtifactStore | None, guard, sessions
) -> None:
    async def _load_slide_pack_blob(
        uri: str,
        *,
        max_bytes: int,
        kind_label: str,
        budget: dict[str, Any],
    ) -> tuple[bytes, str]:
        safe_uri = _assert_uri_in_artifact_store(artifacts, uri, kind_label)
        cache: dict[str, tuple[bytes, str]] = budget.setdefault("pack_cache", {})
        if safe_uri in cache:
            return cache[safe_uri]
        try:
            data = await artifacts.get(safe_uri)
        except (FileNotFoundError, OSError) as exc:
            raise ValueError(f"{kind_label} is unavailable in artifact storage") from exc
        if not data:
            raise ValueError(f"{kind_label} is empty")
        if len(data) > max_bytes:
            raise ValueError(f"{kind_label} exceeds maximum size ({max_bytes} bytes)")
        if budget["total_bytes"] + len(data) > budget["max_total_bytes"]:
            raise ValueError(
                f"total attached assets exceed maximum aggregate size ({budget['max_total_bytes']} bytes)"
            )
        budget["total_bytes"] += len(data)
        blob_key = f"pk{len(cache)}"
        cache[safe_uri] = (data, blob_key)
        return data, blob_key

    @server.tool(
        name="office_slide_packs",
        description=(
            "List and search approved corporate PowerPoint slide packs (global firm defaults and division/group/space "
            "variants) available in this workspace. Shows each pack's `slug`, `scope`, whether it is the active "
            "`is_effective_default`, `when_to_use` guidance, layout count, theme colors/fonts, and harvested corporate "
            "icon categories & sample labels. Pass a pack's `slug` to `office_slide_pack_inspect` to browse its layouts "
            "and accessible corporate icons, or to `office_create(format='pptx', slide_pack='<slug>')`."
        ),
    )
    async def office_slide_packs(query: str = "") -> CallToolResult:
        try:
            call = await guard.check("office_slide_packs")
        except PermissionError as exc:
            return refused(exc)
        lister = getattr(core, "list_task_slide_packs", None)
        if lister is None:
            return text_result(json.dumps({"slide_packs": [], "effective_default_slug": None}))
        try:
            packs = await lister(call.claims.task_id)
        except httpx.HTTPStatusError as exc:
            if exc.response.status_code == 404:
                return text_result(json.dumps({"slide_packs": [], "effective_default_slug": None}))
            return text_result(
                f"could not list corporate slide packs: HTTP {exc.response.status_code}", is_error=True
            )
        except httpx.HTTPError:
            return text_result("could not list corporate slide packs right now", is_error=True)

        permitted_set = set(call.permitted)
        visible: list[dict[str, Any]] = []
        q_low = (query or "").strip().lower()
        q_toks = [t for t in re.findall(r"[a-z0-9]+", q_low) if len(t) >= 2]
        eff_default_slug: str | None = None
        all_labels: set[int] = set()
        for p in packs or []:
            if not isinstance(p, dict):
                continue
            pl = [int(x) for x in (p.get("label_ids") or [])]
            if pl and not (set(pl) <= permitted_set):
                continue
            if p.get("is_effective_default"):
                eff_default_slug = str(p.get("slug") or "")
            if q_low:
                hay = " ".join(
                    [
                        str(p.get("slug") or ""),
                        str(p.get("name") or ""),
                        str(p.get("description") or ""),
                        str(p.get("when_to_use") or ""),
                        str(p.get("scope_label") or ""),
                        " ".join(str(t) for t in (p.get("tags") or [])),
                        " ".join(str(c) for c in (p.get("icon_categories") or [])),
                        " ".join(str(ic) for ic in (p.get("sample_icon_labels") or [])),
                    ]
                ).lower()
                if q_low not in hay and not (q_toks and any(t in hay for t in q_toks)):
                    continue
            all_labels.update(pl)
            visible.append(
                {
                    "pack_id": p.get("pack_id"),
                    "slug": p.get("slug"),
                    "name": p.get("name"),
                    "scope": p.get("scope"),
                    "scope_label": p.get("scope_label"),
                    "is_default": bool(p.get("is_default")),
                    "is_effective_default": bool(p.get("is_effective_default")),
                    "description": p.get("description") or "",
                    "when_to_use": p.get("when_to_use") or "",
                    "tags": list(p.get("tags") or []),
                    "layout_count": int(p.get("layout_count") or 0),
                    "sample_slide_count": int(p.get("sample_slide_count") or 0),
                    "icon_count": int(p.get("icon_count") or 0),
                    "icon_categories": list(p.get("icon_categories") or []),
                    "sample_icon_labels": list(p.get("sample_icon_labels") or [])[:16],
                    "theme_summary": p.get("theme_summary") or {},
                    "has_logos": bool(p.get("has_logo_light") or p.get("has_logo_dark")),
                    "font_count": int(p.get("font_count") or 0),
                    "version": int(p.get("version") or 1),
                }
            )
        payload = {
            "effective_default_slug": eff_default_slug,
            "slide_packs": visible[:25],
        }
        return await labeled_result(
            call,
            core,
            SERVER,
            [],
            extra_label_ids=sorted(all_labels),
            payload=[payload],
            extra_object_ref="slide_packs:list",
        )

    @server.tool(
        name="office_slide_pack_inspect",
        description=(
            "Inspect an approved corporate PowerPoint slide pack by `slug` or `pack_id` (omit `slide_pack` to inspect "
            "this workspace's active default slide pack). Returns its corporate theme colors & fonts, all named Slide "
            "Layouts with roles & placeholders, cloneable sample slides (marking icon-library sheets), and searchable "
            "accessibility-labeled corporate icons (`icon_query` filters icons by label, alt text, or category). "
            "Use returned icon `id` or `label` directly in `office_create` / `office_mutate`."
        ),
    )
    async def office_slide_pack_inspect(
        slide_pack: str | None = None,
        icon_query: str = "",
        include_layouts: bool = True,
        include_icons: bool = True,
    ) -> CallToolResult:
        try:
            call = await guard.check("office_slide_pack_inspect")
        except PermissionError as exc:
            return refused(exc)
        try:
            pack = await _resolve_slide_pack_for_call(
                core, call, ref=slide_pack.strip() if slide_pack else None
            )
        except ValueError as exc:
            return text_result(f"slide pack inspect failed: {exc}", is_error=True)
        if not pack:
            return text_result("no matching corporate slide pack is available here", is_error=True)

        pack_labels = sorted({int(x) for x in (pack.get("label_ids") or [])})
        cat = pack.get("catalog") if isinstance(pack.get("catalog"), dict) else {}
        if not cat and pack.get("template_uri"):
            try:
                async with sessions.use(call, "office_slide_pack_inspect") as held:
                    tpl_b, _ = await _load_slide_pack_blob(
                        str(pack["template_uri"]),
                        max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
                        kind_label="corporate slide pack template",
                        budget={"total_bytes": 0, "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES},
                    )
                    await sessions.taint(call, held, pack_labels or None)
                    wres = await run_office_in_executor(
                        backend,
                        held.handle,
                        "inspect_pptx_template",
                        data=tpl_b,
                        params={"filename": str(pack.get("template_filename") or "pack.potx")},
                    )
                    cat = wres.get("result") if isinstance(wres.get("result"), dict) else {}
            except (ValueError, OfficeWorkerError, SessionBusy) as exc:
                return await labeled_error(core, call, pack_labels, f"slide pack inspect failed: {exc}")

        raw_icons = cat.get("icons") if isinstance(cat.get("icons"), list) else []
        matched_icons = search_harvested_icons(raw_icons, icon_query, limit=60) if include_icons else []
        raw_layouts = cat.get("layouts") if isinstance(cat.get("layouts"), list) else []
        raw_samples = cat.get("sample_slides") if isinstance(cat.get("sample_slides"), list) else []

        detail: dict[str, Any] = {
            "pack_id": pack.get("pack_id"),
            "slug": pack.get("slug"),
            "name": pack.get("name"),
            "scope": pack.get("scope"),
            "scope_label": pack.get("scope_label"),
            "is_default": bool(pack.get("is_default")),
            "is_effective_default": bool(pack.get("is_effective_default")),
            "description": pack.get("description") or "",
            "when_to_use": pack.get("when_to_use") or "",
            "brand_name": pack.get("brand_name") or "",
            "footer_text": pack.get("footer_text") or "",
            "has_logo_light": bool(pack.get("has_logo_light")),
            "has_logo_dark": bool(pack.get("has_logo_dark")),
            "font_filenames": list(pack.get("font_filenames") or []),
            "version": int(pack.get("version") or 1),
            "slide_size": cat.get("slide_size") or {},
            "styling_mode": cat.get("styling_mode") or "theme_master",
            "theme": cat.get("theme") or pack.get("theme_summary") or {},
            "layout_count": int(cat.get("layout_count") or len(raw_layouts)),
            "sample_slides": raw_samples[:25],
            "icon_count": int(cat.get("icon_count") or len(raw_icons)),
            "icon_categories": list(cat.get("icon_categories") or pack.get("icon_categories") or []),
        }
        if include_layouts:
            detail["layouts"] = raw_layouts[:40]
        if include_icons:
            detail["icons"] = matched_icons
            if icon_query:
                detail["icon_query"] = icon_query
                detail["icon_match_count"] = len(matched_icons)

        def _detail_bytes() -> int:
            return len(json.dumps(detail, default=str).encode("utf-8"))

        if _detail_bytes() > MAX_INSPECT_JSON_BYTES:
            if include_icons and len(detail.get("icons", [])) > 25:
                detail["icons"] = detail["icons"][:25]
                detail["icons_truncated"] = True
            if include_layouts and _detail_bytes() > MAX_INSPECT_JSON_BYTES:
                detail["layouts"] = [
                    {
                        k: ly[k]
                        for k in ("index", "name", "role", "master")
                        if isinstance(ly, dict) and k in ly
                    }
                    for ly in detail.get("layouts", [])
                ]
                detail["layouts_compacted"] = True
            while _detail_bytes() > MAX_INSPECT_JSON_BYTES and detail.get("icons"):
                detail["icons"] = detail["icons"][: max(0, len(detail["icons"]) // 2)]
                detail["icons_truncated"] = True
            while _detail_bytes() > MAX_INSPECT_JSON_BYTES and detail.get("sample_slides"):
                detail["sample_slides"] = detail["sample_slides"][: max(0, len(detail["sample_slides"]) // 2)]
            while _detail_bytes() > MAX_INSPECT_JSON_BYTES and detail.get("layouts"):
                detail["layouts"] = detail["layouts"][: max(0, len(detail["layouts"]) // 2)]
                detail["layouts_compacted"] = True
            if _detail_bytes() > MAX_INSPECT_JSON_BYTES:
                for trim_k in ("description", "when_to_use"):
                    if isinstance(detail.get(trim_k), str) and len(detail[trim_k]) > 200:
                        detail[trim_k] = detail[trim_k][:200]

        return await labeled_result(
            call,
            core,
            SERVER,
            [],
            extra_label_ids=pack_labels,
            payload=[detail],
            extra_object_ref=f"slide_pack:{pack.get('pack_id')}@v{pack.get('version', 1)}",
        )
