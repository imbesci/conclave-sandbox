"""What a new presentation is built from: the slide pack or template, logos, fonts and pictures.

A default slide pack nobody asked for never makes a call fail: it is left out, and the answer says so.
"""

from __future__ import annotations

import logging
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import Any

from conclave_mcp_kit import text_result

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office_worker.limits import OfficeWorkerError
from sandbox_mcp.tools.brand_assets import _resolve_pptx_brand_assets
from sandbox_mcp.tools.office_assets import _AssetLoadError
from sandbox_mcp.tools.office_run import MadeFile, OfficeRun, ToolStoppedError
from sandbox_mcp.tools.slide_pack_files import _resolve_slide_pack_for_call

log = logging.getLogger("conclave.sandbox.server")


@dataclass(frozen=True)
class DeckRequest:
    sections: list[dict[str, Any]] | None
    theme: str | dict[str, Any]
    brand: dict[str, Any] | None
    template_path: str | None
    template_artifact_id: str | None
    slide_pack: str | None
    use_default_slide_pack: bool

    @property
    def pack_ref(self) -> str:
        return (self.slide_pack or "").strip()

    @property
    def opted_out(self) -> bool:
        return self.pack_ref.lower() in ("none", "off", "false")

    @property
    def takes_default_pack(self) -> bool:
        return (
            not self.template_path
            and not self.template_artifact_id
            and self.use_default_slide_pack
            and not self.opted_out
            and isinstance(self.theme, str)
            and self.theme.strip().lower() == "institutional"
            and not (isinstance(self.brand, dict) and self.brand.get("colors"))
        )


class DeckAssets:
    def __init__(self, run: OfficeRun, request: DeckRequest) -> None:
        self.run = run
        self.request = request
        self.pack: dict[str, Any] | None = None
        self.is_default_pack = False
        self.warnings: list[str] = []
        self.extras: dict[str, Any] = {}
        self.template_bytes: bytes | None = None
        self.labels: list[int] = []
        self.art_inputs: list[tuple[str, dict]] = []
        self.input_names: list[str] = []
        self.digests: list[str] = []

    async def load(self) -> None:
        if self.request.pack_ref and not self.request.opted_out:
            await self._take_chosen_pack()
        elif self.request.takes_default_pack:
            await self._take_default_pack()
        try:
            await self._load_files()
        except (_AssetLoadError, FileNotFoundError, OSError, ValueError) as exc:
            if not self.is_default_pack:
                raise await self._load_failure(exc) from exc
            log.warning(
                "default corporate slide pack %s failed asset loading; falling back to built-in theme",
                self.pack.get("pack_id"),
            )
            self._leave_out_pack(
                "default corporate slide pack could not be loaded and was skipped; used built-in theme"
            )
            try:
                await self._load_files()
            except (_AssetLoadError, FileNotFoundError, ValueError) as exc2:
                raise await self._load_failure(exc2, hide_paths=False) from exc2

    async def record_reads(self) -> None:
        await self.run.services.sessions.taint(self.run.call, self.run.held, self.labels or None)
        await self.run.record_inputs(self.art_inputs)
        await self.run.record_pack_read(self.pack)

    async def make(
        self,
        snapshot_key: Callable[[list[str]], str],
        make: Callable[[DeliverableProvenance], Awaitable[MadeFile]],
    ) -> MadeFile:
        """Make the file, and once more without the default slide pack if it fails with it."""
        try:
            made = await self._make_once(snapshot_key, make)
        except (ValueError, OfficeWorkerError) as exc:
            if not self.is_default_pack:
                raise await self.run.refusal(f"{self.run.failed}: {exc}") from exc
            log.warning(
                "default corporate slide pack %s failed rendering; falling back to built-in theme",
                self.pack.get("pack_id"),
            )
            self._leave_out_pack(
                "default corporate slide pack combined with attached images exceeded the 10 MB presentation size limit; used built-in theme"
                if "exceeds maximum Office package size" in str(exc)
                else "default corporate slide pack could not be applied and was skipped; used built-in theme"
            )
            try:
                await self._load_files()
                made = await self._make_once(snapshot_key, make)
            except (ValueError, OfficeWorkerError, _AssetLoadError, FileNotFoundError, OSError) as exc2:
                raise await self.run.refusal(f"{self.run.failed}: {exc2}") from exc2
        if made.blocked:
            raise await self.run.refusal(made.blocked)
        if self.warnings:
            told = list(made.meta.get("warnings") or [])
            for warning in self.warnings:
                if warning not in told:
                    told.append(warning)
            made.meta["warnings"] = told[:50]
        return made

    @property
    def pack_summary(self) -> dict[str, Any] | None:
        if self.pack is None:
            return None
        return {
            "pack_id": self.pack.get("pack_id"),
            "slug": self.pack.get("slug"),
            "name": self.pack.get("name"),
            "scope": self.pack.get("scope"),
            "version": int(self.pack.get("version") or 1),
        }

    async def _take_chosen_pack(self) -> None:
        failed = self.run.failed
        if self.request.template_path or self.request.template_artifact_id:
            raise _stopped(
                f"{failed}: specify either slide_pack or template_path/template_artifact_id, not both"
            )
        try:
            self.pack = await _resolve_slide_pack_for_call(
                self.run.core, self.run.call, ref=self.request.pack_ref
            )
        except ValueError as exc:
            raise _stopped(f"{failed}: {exc}") from exc
        if self.pack is None:
            raise _stopped(f"{failed}: that corporate slide pack isn't available here")

    async def _take_default_pack(self) -> None:
        try:
            self.pack = await _resolve_slide_pack_for_call(self.run.core, self.run.call, ref=None)
            self.is_default_pack = self.pack is not None
        except ValueError:
            log.warning("default corporate slide pack lookup failed; falling back to built-in theme")
            self.warnings.append("default corporate slide pack could not be resolved; used built-in theme")

    def _leave_out_pack(self, warning: str) -> None:
        self.pack = None
        self.is_default_pack = False
        self.template_bytes = None
        self.warnings.append(warning)

    async def _load_files(self) -> None:
        (
            self.extras,
            self.template_bytes,
            self.labels,
            self.art_inputs,
            self.input_names,
            self.digests,
        ) = await _resolve_pptx_brand_assets(
            self.run.core,
            self.run.services.backend,
            self.run.services.artifacts,
            self.run.call,
            self.run.held,
            template_path=self.request.template_path,
            template_artifact_id=self.request.template_artifact_id,
            brand=self.request.brand,
            sections=self.request.sections,
            slide_pack_rec=self.pack,
        )

    async def _load_failure(self, exc: Exception, *, hide_paths: bool = True) -> ToolStoppedError:
        failed = self.run.failed
        if isinstance(exc, _AssetLoadError):
            sessions, call, held = self.run.services.sessions, self.run.call, self.run.held
            await sessions.taint(call, held, exc.labels or None)
            await self.run.record_inputs(exc.art_inputs)
            self.run.labels = await sessions.sync_reads(call, held)
            return await self.run.refusal(f"{failed}: {exc}")
        if hide_paths and isinstance(exc, OSError) and (exc.errno is not None or exc.filename is not None):
            return _stopped(f"{failed}: attached asset could not be read")
        return _stopped(f"{failed}: {exc}")

    async def _make_once(
        self,
        snapshot_key: Callable[[list[str]], str],
        make: Callable[[DeliverableProvenance], Awaitable[MadeFile]],
    ) -> MadeFile:
        prov, cited = await self.run.provenance(snapshot_key(self.digests))
        made = await make(prov)
        made.cited = cited
        return made


def _stopped(message: str) -> ToolStoppedError:
    return ToolStoppedError(text_result(message, is_error=True))
