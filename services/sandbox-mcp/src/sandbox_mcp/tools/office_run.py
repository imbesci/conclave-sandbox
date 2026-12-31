"""One call of a tool that makes or changes an Office file: what it works with, and how it ends early."""

from __future__ import annotations

from collections.abc import Awaitable, Callable, Iterable
from dataclasses import dataclass, field
from typing import Any

from conclave_mcp_kit import ArtifactStore, CoreClient
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend
from sandbox_mcp.export_checks.cancelling import _run_in_fresh_thread
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office_worker.in_sandbox import run_office_in_executor
from sandbox_mcp.settings import SERVER
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.provenance import _provenance_for, _task_created_iso
from sandbox_mcp.tools.results import labeled_error
from sandbox_mcp.tools.worker_results import _verify_and_scan_office_output, _whitelist_worker_meta


class ToolStoppedError(Exception):
    """Ends a tool call with this answer, from wherever the call has got to."""

    def __init__(self, result: CallToolResult) -> None:
        super().__init__()
        self.result = result


@dataclass(frozen=True)
class OfficeServices:
    core: CoreClient | None
    backend: Backend | None
    store: SandboxStore | None
    artifacts: ArtifactStore | None
    sessions: Any
    source_snapshots: dict[tuple[str, str], list[str]] = field(default_factory=dict)
    task_created: dict[str, str] = field(default_factory=dict)


@dataclass
class MadeFile:
    """A file as the Office worker returned it, with the reason it may not leave if there is one."""

    data: bytes
    fmt: str
    meta: dict[str, Any]
    blocked: str | None
    prov: DeliverableProvenance
    cited: list[str] = field(default_factory=list)


@dataclass
class OfficeRun:
    services: OfficeServices
    call: Any
    held: Any
    failed: str
    """How an error starts, such as "office create failed"."""
    labels: list[int] = field(default_factory=list)
    """The labels an error carries: of everything read so far."""
    extra_rx: str = ""
    created_iso: str = ""

    @property
    def core(self) -> CoreClient | None:
        return self.services.core

    async def refusal(self, message: str) -> ToolStoppedError:
        return ToolStoppedError(await labeled_error(self.core, self.call, self.labels, message))

    async def load_export_rules(self) -> None:
        rt_cfg = await self.core.runtime_config(max_age=2.0)
        self.extra_rx = str(rt_cfg.get("export_deny_regex") or "")

    async def record_inputs(self, art_inputs: Iterable[tuple[str, dict]]) -> None:
        for art_id_in, art_rec in art_inputs:
            await self.services.sessions.record_input(
                self.held,
                art_id_in,
                str(art_rec["name"]),
                str(art_rec["name"]),
                list(art_rec["label_ids"]),
            )

    async def record_pack_read(self, pack: dict[str, Any] | None) -> None:
        if pack is None:
            return
        label_ids = sorted({int(x) for x in (pack.get("label_ids") or [])})
        if label_ids:
            object_ref = f"slide_pack:{pack.get('pack_id')}@v{pack.get('version', 1)}"
            await self.core.record_reads(
                self.call.claims.task_id,
                SERVER,
                [{"label_id": lid, "object_ref": object_ref} for lid in label_ids],
            )

    async def settle_reads(self) -> None:
        """Take over the labels of everything the session has read, and when its task began."""
        self.labels = await self.services.sessions.sync_reads(self.call, self.held)
        self.created_iso = await _task_created_iso(self.core, self.services.task_created, self.call)

    async def provenance(self, snapshot_key: str) -> tuple[DeliverableProvenance, list[str]]:
        return await _provenance_for(
            self.core,
            self.services.store,
            self.services.source_snapshots,
            self.call,
            created_iso=self.created_iso,
            include_sources=True,
            snapshot_key=snapshot_key,
        )

    async def run_worker(
        self,
        action: str,
        params: dict[str, Any],
        prov: DeliverableProvenance,
        *,
        original_bytes: bytes | None,
        data: bytes | None = None,
        fmt: str | None = None,
    ) -> MadeFile:
        """Make or change the file in the isolated worker, then check and scan what came back."""
        source = {} if data is None else {"data": data}
        res = await run_office_in_executor(
            self.services.backend, self.held.handle, action, **source, params=params, provenance=prov
        )
        made: bytes = res["data"]
        meta = _whitelist_worker_meta(res.get("meta"))
        made_fmt = fmt or str(res["format"]).lower()
        if made_fmt not in ("docx", "xlsx", "pptx"):
            raise ValueError("unsupported Office format")
        blocked = await _run_in_fresh_thread(
            _verify_and_scan_office_output,
            made,
            original_bytes=original_bytes,
            fmt=made_fmt,
            expected_provenance=prov,
            extra_regex=self.extra_rx,
        )
        return MadeFile(made, made_fmt, meta, blocked, prov)


async def answer_or_stop(work: Callable[[], Awaitable[CallToolResult]]) -> CallToolResult:
    try:
        return await work()
    except ToolStoppedError as stopped:
        return stopped.result
