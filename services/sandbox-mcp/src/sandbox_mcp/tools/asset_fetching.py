from __future__ import annotations

import asyncio
import hashlib
import posixpath
from typing import Any

from conclave_mcp_kit import ArtifactStore, CoreClient
from conclave_mcp_kit.guard import Call

from sandbox_mcp.backends import Backend
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.pptx_templates.fonts import validate_font_bytes
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.settings import MAX_PPTX_AUX_ASSETS_BYTES, MAX_PPTX_CUSTOM_FONTS
from sandbox_mcp.tools.office_assets import _AssetLoadError, _fetch_optional_asset_raw
from sandbox_mcp.tools.office_files import _stat_local_sandbox_file, _stat_local_uri_file
from sandbox_mcp.tools.results import loadable
from sandbox_mcp.tools.slide_pack_files import _fetch_slide_pack_blob_raw


def _register_brand_slots(
    template_path: str | None,
    template_artifact_id: str | None,
    brand: dict[str, Any] | None,
    slide_pack_rec: dict[str, Any] | None,
    img_sections,
    raw_font_paths,
    raw_font_aids,
    _register_caller_slot,
    _register_pack_slot,
) -> None:
    if template_path or template_artifact_id:
        _register_caller_slot(
            "template",
            path=template_path,
            artifact_id=template_artifact_id,
            max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
            kind_label="PowerPoint template",
        )
    elif slide_pack_rec is not None and slide_pack_rec.get("template_uri"):
        pack_name = str(
            slide_pack_rec.get("template_filename") or f"{slide_pack_rec.get('slug', 'pack')}.potx"
        )
        _register_pack_slot(
            "template",
            uri=str(slide_pack_rec["template_uri"]),
            max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
            kind_label="corporate slide pack template",
            display_name=f"slide_pack:{slide_pack_rec.get('slug')}/{pack_name}",
        )

    caller_logo = isinstance(brand, dict) and (brand.get("logo_path") or brand.get("logo_artifact_id"))
    caller_logo_dark = isinstance(brand, dict) and (
        brand.get("logo_dark_path") or brand.get("logo_dark_artifact_id")
    )
    if caller_logo:
        assert isinstance(brand, dict)
        _register_caller_slot(
            "logo",
            path=brand.get("logo_path"),
            artifact_id=brand.get("logo_artifact_id"),
            max_bytes=5_000_000,
            kind_label="brand logo",
        )
    elif slide_pack_rec is not None and slide_pack_rec.get("logo_light_uri"):
        _register_pack_slot(
            "logo",
            uri=str(slide_pack_rec["logo_light_uri"]),
            max_bytes=5_000_000,
            kind_label="slide pack light logo",
            display_name=str(slide_pack_rec.get("logo_light_filename") or "logo.png"),
        )

    if caller_logo_dark:
        assert isinstance(brand, dict)
        _register_caller_slot(
            "logo_dark",
            path=brand.get("logo_dark_path"),
            artifact_id=brand.get("logo_dark_artifact_id"),
            max_bytes=5_000_000,
            kind_label="dark brand logo",
        )
    elif slide_pack_rec is not None and slide_pack_rec.get("logo_dark_uri"):
        _register_pack_slot(
            "logo_dark",
            uri=str(slide_pack_rec["logo_dark_uri"]),
            max_bytes=5_000_000,
            kind_label="slide pack dark logo",
            display_name=str(slide_pack_rec.get("logo_dark_filename") or "logo-dark.png"),
        )

    has_caller_fonts = bool(raw_font_paths or raw_font_aids)
    for fp in raw_font_paths:
        _register_caller_slot("font", path=fp, max_bytes=4_000_000, kind_label="font")
    for fa_id in raw_font_aids:
        _register_caller_slot("font", artifact_id=fa_id, max_bytes=4_000_000, kind_label="font")
    if not has_caller_fonts and slide_pack_rec is not None and isinstance(slide_pack_rec.get("fonts"), list):
        for pf in slide_pack_rec["fonts"][:MAX_PPTX_CUSTOM_FONTS]:
            if not isinstance(pf, dict) or not pf.get("uri"):
                continue
            _register_pack_slot(
                "font",
                uri=str(pf["uri"]),
                max_bytes=4_000_000,
                kind_label="slide pack font",
                display_name=str(pf.get("filename") or "brand.ttf"),
            )

    for idx, img_spec in img_sections:
        _register_caller_slot(
            "slide_image",
            path=img_spec.get("path"),
            artifact_id=img_spec.get("artifact_id"),
            max_bytes=5_000_000,
            kind_label=f"slide {idx + 1} image",
            meta=idx,
        )


async def _fetch_artifacts_in_batches(
    core: CoreClient | None,
    backend: Backend | None,
    call: Call,
    held: SessionLease,
    budget: dict[str, Any],
    unique_fetches: dict[tuple[str, str], dict[str, Any]],
    fetched: dict[tuple[str, str], Any],
):
    art_meta_map: dict[tuple[str, str], dict | None] = {}
    art_fkeys = [k for k, v in unique_fetches.items() if not v["is_pack"] and v["art_id"]]
    if art_fkeys:
        meta_sem = asyncio.Semaphore(4)

        async def _lookup_art_meta(fkey: tuple[str, str], aid: str) -> tuple[tuple[str, str], Any]:
            async with meta_sem:
                try:
                    return fkey, await loadable(core, call, aid)
                except Exception as exc:
                    return fkey, exc

        for fkey, mres in await asyncio.gather(
            *(_lookup_art_meta(k, str(unique_fetches[k]["art_id"])) for k in art_fkeys)
        ):
            if isinstance(mres, Exception):
                fetched[fkey] = mres
            elif not mres:
                fetched[fkey] = FileNotFoundError(
                    f"{unique_fetches[fkey]['kind_label']} artifact isn't available here"
                )
            else:
                art_meta_map[fkey] = mres

    pre_caller_bytes = 0
    pre_pack_bytes = 0
    for fkey, spec in unique_fetches.items():
        if fkey in fetched:
            continue
        if spec["is_pack"]:
            st_sz = _stat_local_uri_file(spec["uri"])
            if st_sz is not None:
                if st_sz > spec["max_bytes"]:
                    fetched[fkey] = ValueError(
                        f"{spec['kind_label']} exceeds maximum size ({spec['max_bytes']} bytes)"
                    )
                    continue
                pre_pack_bytes += st_sz
        elif spec["art_id"]:
            art_m = art_meta_map.get(fkey)
            decl = art_m.get("size_bytes") if isinstance(art_m, dict) else None
            if isinstance(decl, int) and decl >= 0:
                if decl > spec["max_bytes"]:
                    fetched[fkey] = ValueError(
                        f"{spec['kind_label']} exceeds maximum size ({spec['max_bytes']} bytes)"
                    )
                    continue
                pre_caller_bytes += decl
        elif spec["path"]:
            st_sz = _stat_local_sandbox_file(backend, held, spec["path"])
            if st_sz is not None:
                if st_sz > spec["max_bytes"]:
                    fetched[fkey] = ValueError(
                        f"{spec['kind_label']} exceeds maximum size ({spec['max_bytes']} bytes)"
                    )
                    continue
                pre_caller_bytes += st_sz

    if pre_caller_bytes > budget["max_total_bytes"]:
        raise ValueError(
            f"total attached assets exceed maximum aggregate size ({budget['max_total_bytes']} bytes)"
        )
    return art_meta_map, pre_pack_bytes


async def _fetch_unique_assets(
    core: CoreClient | None,
    backend: Backend | None,
    artifacts: ArtifactStore | None,
    call: Call,
    held: SessionLease,
    budget: dict[str, Any],
    pack_budget: dict[str, Any],
    unique_fetches: dict[tuple[str, str], dict[str, Any]],
    fetched: dict[tuple[str, str], Any],
) -> None:
    if unique_fetches:
        art_meta_map, pre_pack_bytes = await _fetch_artifacts_in_batches(
            core, backend, call, held, budget, unique_fetches, fetched
        )
        if pre_pack_bytes > pack_budget["max_total_bytes"]:
            raise ValueError(
                f"total attached assets exceed maximum aggregate size ({pack_budget['max_total_bytes']} bytes)"
            )

        pending_fetches = [(k, v) for k, v in unique_fetches.items() if k not in fetched]
        if pending_fetches:
            fetch_sem = asyncio.Semaphore(4)
            running_bytes = {"caller": 0, "pack": 0}

            async def _do_fetch(fkey: tuple[str, str], spec: dict[str, Any]) -> tuple[tuple[str, str], Any]:
                async with fetch_sem:
                    bucket = "pack" if spec["is_pack"] else "caller"
                    max_tot = pack_budget["max_total_bytes"] if spec["is_pack"] else budget["max_total_bytes"]
                    remaining = max_tot - running_bytes[bucket]
                    if remaining <= 0:
                        return fkey, ValueError(
                            f"total attached assets exceed maximum aggregate size ({max_tot} bytes)"
                        )
                    eff_max = min(spec["max_bytes"], remaining)
                    try:
                        if spec["is_pack"]:
                            res = await _fetch_slide_pack_blob_raw(
                                artifacts, spec["uri"], max_bytes=eff_max, kind_label=spec["kind_label"]
                            )
                            running_bytes[bucket] += len(res)
                        else:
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
                                preloaded_art=art_meta_map.get(fkey),
                            )
                            running_bytes[bucket] += len(res[0])
                        return fkey, res
                    except Exception as exc:
                        return fkey, exc

            for fkey, res in await asyncio.gather(*(_do_fetch(k, v) for k, v in pending_fetches)):
                fetched[fkey] = res


def _place_one_asset(
    budget: dict[str, Any], pack_budget: dict[str, Any], _track_loaded, pack_labels_all, slot, res, fkey
):
    if slot["is_pack"]:
        data_b: bytes = res
        if len(data_b) > slot["max_bytes"]:
            raise ValueError(f"{slot['kind_label']} exceeds maximum size ({slot['max_bytes']} bytes)")
        pcache = pack_budget["cache"]
        if fkey in pcache:
            bkey = pcache[fkey]
        else:
            if pack_budget["total_bytes"] + len(data_b) > pack_budget["max_total_bytes"]:
                raise ValueError(
                    f"total attached assets exceed maximum aggregate size ({pack_budget['max_total_bytes']} bytes)"
                )
            pack_budget["total_bytes"] += len(data_b)
            bkey = f"pk{len(pcache)}"
            pcache[fkey] = bkey
        name = slot["display_name"]
        _track_loaded(data_b, name, pack_labels_all, None, None, bkey)
    else:
        data_b, name, lbls, art_rec = res
        if len(data_b) > slot["max_bytes"]:
            raise ValueError(f"{slot['kind_label']} exceeds maximum size ({slot['max_bytes']} bytes)")
        ccache = budget["cache"]
        if fkey in ccache:
            bkey = ccache[fkey]
        else:
            if budget["total_bytes"] + len(data_b) > budget["max_total_bytes"]:
                raise ValueError(
                    f"total attached assets exceed maximum aggregate size ({budget['max_total_bytes']} bytes)"
                )
            budget["total_bytes"] += len(data_b)
            bkey = f"b{len(ccache)}"
            ccache[fkey] = bkey
        _track_loaded(data_b, name, lbls, art_rec, slot.get("art_id"), bkey)
    return data_b, bkey, name


async def _place_fetched_assets(
    slide_pack_rec: dict[str, Any] | None,
    budget: dict[str, Any],
    pack_budget: dict[str, Any],
    worker_extras: dict[str, Any],
    asset_blobs_b64: dict[str, str],
    template_bytes: bytes | None,
    extra_labels: list[int],
    art_inputs: list[tuple[str, dict]],
    seen_art_ids: set[str],
    digests: list[str],
    slots: list[dict[str, Any]],
    fetched: dict[tuple[str, str], Any],
    _track_loaded,
) -> bytes | None:
    pack_labels_all = [int(x) for x in (slide_pack_rec.get("label_ids") or [])] if slide_pack_rec else []
    for slot in slots:
        res = fetched.get(slot["fkey"])
        if isinstance(res, Exception) or res is None:
            continue
        if slot["is_pack"]:
            extra_labels.extend(pack_labels_all)
        else:
            _, _, lbls, art_rec = res
            extra_labels.extend(lbls)
            aid = slot.get("art_id")
            if art_rec and aid and aid not in seen_art_ids:
                seen_art_ids.add(aid)
                art_inputs.append((aid, art_rec))

    custom_font_keys: list[list[str]] = []
    slide_image_keys: dict[str, str] = {}
    try:
        for slot in slots:
            fkey = slot["fkey"]
            res = fetched[fkey]
            if isinstance(res, Exception):
                raise res
            role = slot["role"]
            data_b, bkey, name = _place_one_asset(
                budget, pack_budget, _track_loaded, pack_labels_all, slot, res, fkey
            )

            sha16 = hashlib.sha256(data_b).hexdigest()[:16]
            if role == "template":
                await _run_in_fresh_thread(validate_office_input_bounds, data_b)
                template_bytes = data_b
                worker_extras["template_key"] = bkey
                if slot["is_pack"] and slide_pack_rec is not None:
                    digests.append(
                        f"pack:{slide_pack_rec.get('pack_id')}:v{slide_pack_rec.get('version', 1)}:{sha16}"
                    )
                else:
                    digests.append(f"tpl:{sha16}")
            elif role == "logo":
                worker_extras["logo_key"] = bkey
                digests.append(f"logo:{sha16}")
            elif role == "logo_dark":
                worker_extras["logo_dark_key"] = bkey
                digests.append(f"logo_dark:{sha16}")
            elif role == "font":
                validate_font_bytes(data_b)
                custom_font_keys.append([posixpath.basename(name), bkey])
                digests.append(f"font:{sha16}")
            elif role == "slide_image":
                idx = int(slot["meta"])
                slide_image_keys[str(idx)] = bkey
                digests.append(f"img{idx}:{sha16}")

        if custom_font_keys:
            worker_extras["custom_font_keys"] = custom_font_keys
        if slide_image_keys:
            worker_extras["slide_image_keys"] = slide_image_keys
        if asset_blobs_b64:
            worker_extras["asset_blobs_b64"] = asset_blobs_b64
    except (FileNotFoundError, ValueError) as exc:
        if extra_labels or art_inputs:
            raise _AssetLoadError(str(exc), extra_labels, art_inputs) from exc
        raise
    return template_bytes
