from __future__ import annotations

import base64
from typing import Any

from conclave_mcp_kit import ArtifactStore, CoreClient
from conclave_mcp_kit.guard import Call

from sandbox_mcp.backends import Backend, safe_user_path
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.settings import MAX_PPTX_AUX_ASSETS_BYTES, MAX_PPTX_CUSTOM_FONTS, MAX_PPTX_IMAGES
from sandbox_mcp.tools.asset_fetching import (
    _fetch_unique_assets,
    _place_fetched_assets,
    _register_brand_slots,
)
from sandbox_mcp.tools.office_files import _assert_uri_in_artifact_store


def _collect_asset_slots(
    artifacts: ArtifactStore | None,
    template_path: str | None,
    template_artifact_id: str | None,
    brand: dict[str, Any] | None,
    slide_pack_rec: dict[str, Any] | None,
    img_sections,
    raw_font_paths,
    raw_font_aids,
):
    slots: list[dict[str, Any]] = []
    unique_fetches: dict[tuple[str, str], dict[str, Any]] = {}

    def _register_caller_slot(
        role: str,
        *,
        path: Any = None,
        artifact_id: Any = None,
        max_bytes: int,
        kind_label: str,
        meta: Any = None,
    ) -> None:
        if bool(path) == bool(artifact_id):
            raise ValueError(f"{kind_label} requires exactly one of path or artifact_id")
        if path is not None and not isinstance(path, str):
            raise ValueError(f"{kind_label} path must be a string")
        if artifact_id is not None and not isinstance(artifact_id, str):
            raise ValueError(f"{kind_label} artifact_id must be a string")
        if artifact_id:
            fkey = ("art", str(artifact_id))
        else:
            fkey = ("path", safe_user_path(path or ""))
        slots.append(
            {
                "role": role,
                "is_pack": False,
                "fkey": fkey,
                "path": fkey[1] if fkey[0] == "path" else None,
                "art_id": fkey[1] if fkey[0] == "art" else None,
                "max_bytes": max_bytes,
                "kind_label": kind_label,
                "meta": meta,
            }
        )
        prev = unique_fetches.get(fkey)
        if prev is None:
            unique_fetches[fkey] = {
                "is_pack": False,
                "path": fkey[1] if fkey[0] == "path" else None,
                "art_id": fkey[1] if fkey[0] == "art" else None,
                "max_bytes": max_bytes,
                "kind_label": kind_label,
            }
        elif max_bytes > prev["max_bytes"]:
            prev["max_bytes"] = max_bytes

    def _register_pack_slot(
        role: str, *, uri: str, max_bytes: int, kind_label: str, display_name: str, meta: Any = None
    ) -> None:
        safe_uri = _assert_uri_in_artifact_store(artifacts, uri, kind_label)
        fkey = ("pack", safe_uri)
        slots.append(
            {
                "role": role,
                "is_pack": True,
                "fkey": fkey,
                "uri": safe_uri,
                "max_bytes": max_bytes,
                "kind_label": kind_label,
                "display_name": display_name,
                "meta": meta,
            }
        )
        prev = unique_fetches.get(fkey)
        if prev is None:
            unique_fetches[fkey] = {
                "is_pack": True,
                "uri": safe_uri,
                "max_bytes": max_bytes,
                "kind_label": kind_label,
            }
        elif max_bytes > prev["max_bytes"]:
            prev["max_bytes"] = max_bytes

    _register_brand_slots(
        template_path,
        template_artifact_id,
        brand,
        slide_pack_rec,
        img_sections,
        raw_font_paths,
        raw_font_aids,
        _register_caller_slot,
        _register_pack_slot,
    )
    return slots, unique_fetches


def _pass_brand_to_worker(
    brand: dict[str, Any] | None, slide_pack_rec: dict[str, Any] | None, worker_extras: dict[str, Any]
) -> None:
    merged_brand: dict[str, Any] = {}
    if slide_pack_rec is not None:
        if slide_pack_rec.get("brand_name"):
            merged_brand["brand_name"] = str(slide_pack_rec["brand_name"])
        if slide_pack_rec.get("footer_text"):
            merged_brand["footer_text"] = str(slide_pack_rec["footer_text"])
        if slide_pack_rec.get("logo_position"):
            merged_brand["logo_position"] = str(slide_pack_rec["logo_position"])
        if slide_pack_rec.get("logo_width_in") is not None:
            merged_brand["logo_width_in"] = float(slide_pack_rec["logo_width_in"])
    if isinstance(brand, dict):
        for k, v in brand.items():
            if k not in (
                "logo_path",
                "logo_artifact_id",
                "logo_dark_path",
                "logo_dark_artifact_id",
                "font_paths",
                "font_artifact_ids",
            ):
                merged_brand[k] = v
    if merged_brand:
        worker_extras["brand"] = merged_brand


def _chosen_fonts(brand: dict[str, Any] | None) -> tuple[list[str], list[str]]:
    raw_font_paths = [
        fp.strip()
        for fp in (brand.get("font_paths") or [] if isinstance(brand, dict) else [])
        if isinstance(fp, str) and fp.strip()
    ]
    raw_font_aids = [
        fa.strip()
        for fa in (brand.get("font_artifact_ids") or [] if isinstance(brand, dict) else [])
        if isinstance(fa, str) and fa.strip()
    ]
    if len(raw_font_paths) + len(raw_font_aids) > MAX_PPTX_CUSTOM_FONTS:
        raise ValueError(f"at most {MAX_PPTX_CUSTOM_FONTS} custom fonts may be attached per deck")
    return raw_font_paths, raw_font_aids


async def _resolve_pptx_brand_assets(
    core: CoreClient | None,
    backend: Backend | None,
    artifacts: ArtifactStore | None,
    call: Call,
    held: SessionLease,
    *,
    template_path: str | None,
    template_artifact_id: str | None,
    brand: dict[str, Any] | None,
    sections: list[dict[str, Any]] | None,
    slide_pack_rec: dict[str, Any] | None = None,
) -> tuple[dict[str, Any], bytes | None, list[int], list[tuple[str, dict]], list[str], list[str]]:
    """Load corporate template (or registered slide pack), brand logos, custom fonts, and per-section images
    concurrently with strict H1 caps, blob deduplication, and full incremental IFC label tracking on both
    success and error paths."""
    img_sections = [
        (idx, sec["image"])
        for idx, sec in enumerate(sections or [])
        if isinstance(sec, dict)
        and isinstance(sec.get("image"), dict)
        and (sec["image"].get("path") or sec["image"].get("artifact_id"))
    ]
    if len(img_sections) > MAX_PPTX_IMAGES:
        raise ValueError(f"at most {MAX_PPTX_IMAGES} slide images may be attached per deck")

    raw_font_paths, raw_font_aids = _chosen_fonts(brand)

    budget: dict[str, Any] = {
        "total_bytes": 0,
        "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES,
        "cache": {},
    }
    pack_budget: dict[str, Any] = {
        "total_bytes": 0,
        "max_total_bytes": MAX_PPTX_AUX_ASSETS_BYTES,
        "cache": {},
    }
    worker_extras: dict[str, Any] = {}
    asset_blobs_b64: dict[str, str] = {}
    template_bytes: bytes | None = None
    extra_labels: list[int] = []
    art_inputs: list[tuple[str, dict]] = []
    seen_art_ids: set[str] = set()
    input_names: list[str] = []
    digests: list[str] = []

    def _track_loaded(
        raw_b: bytes, name: str, lbls: list[int], art_rec: dict | None, art_id: str | None, bkey: str
    ) -> None:
        if bkey not in asset_blobs_b64:
            asset_blobs_b64[bkey] = base64.b64encode(raw_b).decode("ascii")
        extra_labels.extend(lbls)
        if art_rec and art_id and art_id not in seen_art_ids:
            seen_art_ids.add(art_id)
            art_inputs.append((art_id, art_rec))
        if name not in input_names:
            input_names.append(name)

    _pass_brand_to_worker(brand, slide_pack_rec, worker_extras)

    slots, unique_fetches = _collect_asset_slots(
        artifacts,
        template_path,
        template_artifact_id,
        brand,
        slide_pack_rec,
        img_sections,
        raw_font_paths,
        raw_font_aids,
    )

    fetched: dict[tuple[str, str], Any] = {}
    await _fetch_unique_assets(
        core, backend, artifacts, call, held, budget, pack_budget, unique_fetches, fetched
    )

    template_bytes = await _place_fetched_assets(
        slide_pack_rec,
        budget,
        pack_budget,
        worker_extras,
        asset_blobs_b64,
        template_bytes,
        extra_labels,
        art_inputs,
        seen_art_ids,
        digests,
        slots,
        fetched,
        _track_loaded,
    )

    return worker_extras, template_bytes, sorted(set(extra_labels)), art_inputs, input_names, digests
