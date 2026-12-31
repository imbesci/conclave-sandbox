from __future__ import annotations

import asyncio
from typing import Any

from conclave_mcp_kit import ArtifactStore, CoreClient

from sandbox_mcp.backends import Backend
from sandbox_mcp.settings import MAX_PPTX_AUX_ASSETS_BYTES, SERVER
from sandbox_mcp.tools.office_files import _stat_local_sandbox_file
from sandbox_mcp.tools.results import loadable
from sandbox_mcp.tools.slide_pack_files import _fetch_slide_pack_blob_raw, _resolve_slide_pack_for_call


async def _load_pack_for_edit(
    operations: list[dict[str, Any]],
    core: CoreClient | None,
    call,
    mut_pack_rec: dict[str, Any] | None,
    mut_pack_is_auto,
):
    if any(
        isinstance(ro, dict)
        and str(ro.get("op") or "").strip().lower() in ("add_icon", "add_slide")
        and (
            str(ro.get("icon") or "").strip().lower().startswith(("pack:", "corp:", "brand:", "template:"))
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
    return mut_pack_rec, mut_pack_is_auto


async def _check_operation_assets(
    core: CoreClient | None,
    backend: Backend | None,
    call,
    held,
    unique_op_fetches: dict[tuple[str, str], dict[str, Any]],
    op_fetched: dict[tuple[str, str], Any],
):
    op_art_meta: dict[tuple[str, str], dict | None] = {}
    op_art_fkeys = [k for k, v in unique_op_fetches.items() if v["art_id"]]
    if op_art_fkeys:
        msem = asyncio.Semaphore(4)

        async def _lookup_op_art(fkey: tuple[str, str], aid: str) -> tuple[tuple[str, str], Any]:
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
    return op_art_meta, pre_op_bytes


def _take_image_source(op_copy):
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
    return img_p, img_aid


async def _fetch_pack_and_images(
    artifacts: ArtifactStore | None,
    unique_op_fetches: dict[tuple[str, str], dict[str, Any]],
    mut_pack_rec: dict[str, Any] | None,
    op_fetched: dict[tuple[str, str], Any],
    mp_result: Any,
    has_mp_fetch,
    mut_sem,
    _fetch_op_img,
) -> Any:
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
    return mp_result


async def _record_pack_labels(core: CoreClient | None, call, mut_pack_rec: dict[str, Any] | None) -> None:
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
