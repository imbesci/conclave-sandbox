"""The pictures and the slide pack that the operations of an edit ask for."""

from __future__ import annotations

import asyncio
import base64
import hashlib
from dataclasses import dataclass
from typing import Any

from sandbox_mcp.backends import safe_user_path
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.office.zip_files.checking import validate_office_input_bounds
from sandbox_mcp.settings import MAX_PPTX_AUX_ASSETS_BYTES, MAX_PPTX_IMAGES
from sandbox_mcp.tools.office_assets import _fetch_optional_asset_raw
from sandbox_mcp.tools.office_files import _stat_local_sandbox_file
from sandbox_mcp.tools.office_run import OfficeRun
from sandbox_mcp.tools.results import loadable
from sandbox_mcp.tools.slide_pack_files import _fetch_slide_pack_blob_raw, _resolve_slide_pack_for_call

_MAX_IMAGE_BYTES = 5_000_000
_PACK_ICON_PREFIXES = ("pack:", "corp:", "brand:", "template:")
_PACK_KEY = "pk0"

ImageKey = tuple[str, str]
"""("art", artifact id) or ("path", path in the workspace)."""


@dataclass(frozen=True)
class _ImageSlot:
    """Where in the operations a picture goes."""

    index: int
    operation: dict[str, Any]
    key: ImageKey
    artifact_id: str | None


class EditAssets:
    def __init__(self, run: OfficeRun, operations: list[dict[str, Any]]) -> None:
        self.run = run
        self.asked = operations
        self.operations: list[dict[str, Any]] = []
        self.pack: dict[str, Any] | None = None
        self.is_default_pack = False
        self.labels: list[int] = []
        self.art_inputs: list[tuple[str, dict]] = []
        self.input_names: list[str] = []
        self.digests: list[str] = []
        self._blobs_b64: dict[str, str] = {}
        self._slots: list[_ImageSlot] = []
        self._kind_labels: dict[ImageKey, str] = {}
        self._fetched: dict[ImageKey, Any] = {}
        self._fetched_bytes = 0
        self._fetches = asyncio.Semaphore(4)

    async def load(self, slide_pack: str | None) -> None:
        for index, raw_op in enumerate(self.asked):
            await self._take_operation(index, raw_op)
        await self._choose_pack((slide_pack or "").strip())
        has_pack_file = self.pack is not None and bool(self.pack.get("template_uri"))
        pack_file = await self._fetch_files(has_pack_file) if self._kind_labels or has_pack_file else None
        for slot in self._slots:
            found = self._fetched.get(slot.key)
            if not isinstance(found, Exception) and found is not None:
                self._add_error_labels(found[2])
        await self._attach_images()
        if has_pack_file:
            await self._attach_pack(pack_file)

    def worker_params(self) -> dict[str, Any]:
        return {
            **({"asset_blobs_b64": self._blobs_b64} if self._blobs_b64 else {}),
            **({"pack_template_key": _PACK_KEY} if _PACK_KEY in self._blobs_b64 else {}),
        }

    def _add_error_labels(self, label_ids: list[int]) -> None:
        self.run.labels = sorted({*self.run.labels, *label_ids})

    async def _refuse(self, message: str) -> None:
        raise await self.run.refusal(f"{self.run.failed}: {message}")

    async def _take_operation(self, index: int, raw_op: Any) -> None:
        if not isinstance(raw_op, dict):
            self.operations.append(raw_op)
            return
        operation = dict(raw_op)
        if any(operation.get(k) is not None for k in ("image_b64", "image_bytes")):
            await self._refuse("pass image_path or image_artifact_id instead of inline image_b64/image_bytes")
        path, artifact_id = _take_image_source(operation)
        if path or artifact_id:
            await self._take_image(index, operation, path, artifact_id)
        self.operations.append(operation)

    async def _take_image(self, index: int, operation: dict[str, Any], path: Any, artifact_id: Any) -> None:
        if len(self._slots) >= MAX_PPTX_IMAGES:
            await self._refuse(f"at most {MAX_PPTX_IMAGES} images may be attached per call")
        kind_label = f"operation {index} image"
        if bool(path) == bool(artifact_id):
            await self._refuse(f"{kind_label} requires exactly one of path or artifact_id")
        if path is not None and not isinstance(path, str):
            await self._refuse(f"{kind_label} path must be a string")
        if artifact_id is not None and not isinstance(artifact_id, str):
            await self._refuse(f"{kind_label} artifact_id must be a string")
        key = ("art", str(artifact_id)) if artifact_id else ("path", safe_user_path(path or ""))
        self._slots.append(_ImageSlot(index, operation, key, artifact_id))
        self._kind_labels.setdefault(key, kind_label)

    async def _choose_pack(self, pack_ref: str) -> None:
        core, call = self.run.core, self.run.call
        if pack_ref and pack_ref.lower() not in ("none", "off", "false"):
            try:
                self.pack = await _resolve_slide_pack_for_call(core, call, ref=pack_ref)
            except ValueError as exc:
                await self._refuse(str(exc))
            if self.pack is None:
                await self._refuse("that corporate slide pack isn't available here")
        elif any(_uses_pack_icon(operation) for operation in self.asked):
            try:
                self.pack = await _resolve_slide_pack_for_call(core, call, ref=None)
                self.is_default_pack = self.pack is not None
            except ValueError:
                self.pack = None

    async def _fetch_files(self, has_pack_file: bool) -> Any:
        """Fetch the pictures and return the slide pack, or the exception that stopped it."""
        artifacts_found = await self._look_up_artifacts()
        if self._declared_bytes(artifacts_found) > MAX_PPTX_AUX_ASSETS_BYTES:
            await self._refuse(_too_large())
        images = [
            self._fetch_image(key, artifacts_found.get(key))
            for key in self._kind_labels
            if key not in self._fetched
        ]
        if has_pack_file:
            *_, pack_file = await asyncio.gather(*images, self._fetch_pack())
            return pack_file
        await asyncio.gather(*images)
        return None

    async def _look_up_artifacts(self) -> dict[ImageKey, dict]:
        lookups = asyncio.Semaphore(4)

        async def look_up(key: ImageKey) -> Any:
            async with lookups:
                try:
                    return await loadable(self.run.core, self.run.call, key[1])
                except Exception as exc:
                    return exc

        found: dict[ImageKey, dict] = {}
        keys = [key for key in self._kind_labels if key[0] == "art"]
        for key, result in zip(keys, await asyncio.gather(*map(look_up, keys)), strict=True):
            if isinstance(result, Exception):
                self._fetched[key] = result
            elif not result:
                self._fetched[key] = FileNotFoundError(
                    f"{self._kind_labels[key]} artifact isn't available here"
                )
            else:
                found[key] = result
        return found

    def _declared_bytes(self, artifacts_found: dict[ImageKey, dict]) -> int:
        """Add up the sizes known before anything is fetched. A picture that is too large is not fetched at all."""
        total = 0
        for key, kind_label in self._kind_labels.items():
            if key in self._fetched:
                continue
            if key[0] == "art":
                size = artifacts_found[key].get("size_bytes")
                if not isinstance(size, int) or size < 0:
                    continue
            else:
                size = _stat_local_sandbox_file(self.run.services.backend, self.run.held, key[1])
                if size is None:
                    continue
            if size > _MAX_IMAGE_BYTES:
                self._fetched[key] = ValueError(
                    f"{kind_label} exceeds maximum size ({_MAX_IMAGE_BYTES} bytes)"
                )
                continue
            total += size
        return total

    async def _fetch_image(self, key: ImageKey, artifact: dict | None) -> None:
        async with self._fetches:
            remaining = MAX_PPTX_AUX_ASSETS_BYTES - self._fetched_bytes
            if remaining <= 0:
                self._fetched[key] = ValueError(_too_large())
                return
            try:
                found = await _fetch_optional_asset_raw(
                    self.run.core,
                    self.run.services.backend,
                    self.run.services.artifacts,
                    self.run.call,
                    self.run.held,
                    path=key[1] if key[0] == "path" else None,
                    artifact_id=key[1] if key[0] == "art" else None,
                    max_bytes=min(_MAX_IMAGE_BYTES, remaining),
                    kind_label=self._kind_labels[key],
                    preloaded_art=artifact,
                )
                self._fetched_bytes += len(found[0])
                self._fetched[key] = found
            except Exception as exc:
                self._fetched[key] = exc

    async def _fetch_pack(self) -> Any:
        async with self._fetches:
            try:
                return await _fetch_slide_pack_blob_raw(
                    self.run.services.artifacts,
                    str(self.pack["template_uri"]),
                    max_bytes=MAX_PPTX_AUX_ASSETS_BYTES,
                    kind_label="corporate slide pack template",
                )
            except Exception as exc:
                return exc

    async def _attach_images(self) -> None:
        attached: dict[ImageKey, str] = {}
        total_bytes = 0
        for slot in self._slots:
            found = self._fetched[slot.key]
            if isinstance(found, (FileNotFoundError, ValueError)):
                await self._refuse(str(found))
            if isinstance(found, Exception):
                raise found
            data, name, label_ids, artifact = found
            if slot.key not in attached:
                if total_bytes + len(data) > MAX_PPTX_AUX_ASSETS_BYTES:
                    await self._refuse(_too_large())
                total_bytes += len(data)
                attached[slot.key] = f"b{len(attached)}"
                self._blobs_b64[attached[slot.key]] = base64.b64encode(data).decode("ascii")
            slot.operation["image_key"] = attached[slot.key]
            self.labels.extend(label_ids)
            self._add_error_labels(label_ids)
            if artifact and slot.artifact_id and slot.artifact_id not in {aid for aid, _ in self.art_inputs}:
                self.art_inputs.append((slot.artifact_id, artifact))
            if name not in self.input_names:
                self.input_names.append(name)
            self.digests.append(f"op{slot.index}:{hashlib.sha256(data).hexdigest()[:16]}")

    async def _attach_pack(self, pack_file: Any) -> None:
        try:
            if isinstance(pack_file, Exception):
                raise pack_file
            await _run_in_fresh_thread(validate_office_input_bounds, pack_file)
        except (FileNotFoundError, OSError, ValueError) as exc:
            if not self.is_default_pack:
                await self._refuse(str(exc))
            self.pack = None
            return
        self._blobs_b64[_PACK_KEY] = base64.b64encode(pack_file).decode("ascii")
        label_ids = [int(x) for x in (self.pack.get("label_ids") or [])]
        self.labels.extend(label_ids)
        self._add_error_labels(label_ids)
        self.input_names.append(f"slide_pack:{self.pack.get('slug')}")
        self.digests.append(
            f"pack:{self.pack.get('pack_id')}:v{self.pack.get('version', 1)}:{hashlib.sha256(pack_file).hexdigest()[:16]}"
        )


def _too_large() -> str:
    return f"total attached assets exceed maximum aggregate size ({MAX_PPTX_AUX_ASSETS_BYTES} bytes)"


def _uses_pack_icon(operation: Any) -> bool:
    if not isinstance(operation, dict):
        return False
    if str(operation.get("op") or "").strip().lower() not in ("add_icon", "add_slide"):
        return False
    lists = [operation.get(key) for key in ("metrics", "columns", "icon_items", "steps")]
    items = [
        operation,
        operation.get("callout"),
        *(item for found in lists if isinstance(found, list) for item in found),
    ]
    return any(
        isinstance(item, dict) and str(item.get("icon") or "").strip().lower().startswith(_PACK_ICON_PREFIXES)
        for item in items
    )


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
