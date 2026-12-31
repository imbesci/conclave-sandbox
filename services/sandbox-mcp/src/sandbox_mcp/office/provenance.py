from __future__ import annotations

from dataclasses import dataclass, field


@dataclass(frozen=True)
class DeliverableProvenance:
    space_id: str
    epoch: int
    task_id: str
    root_task_id: str
    sources: list[str] = field(default_factory=list)
    generated_at: str = "2026-01-01T00:00:00Z"

    @property
    def watermark(self) -> str:
        src_preview = ", ".join(self.sources[:6]) if self.sources else "workspace-derived"
        if len(self.sources) > 6:
            src_preview += f" (+{len(self.sources) - 6} more)"
        return (
            f"CONCLAVE VERIFIED · Space {self.space_id} · Epoch {self.epoch} · "
            f"Task {self.root_task_id} · Sources: {src_preview}"
        )
