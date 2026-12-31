"""What a new presentation holds, worked out before the first slide is built."""

from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass, field
from typing import Any

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.pptx_builder.sections import _normalize_section as _normalize_pptx_section

_CONTENT_FIELDS = (
    "bullets",
    "text",
    "metrics",
    "table",
    "chart",
    "columns",
    "icon_items",
    "steps",
    "callout",
)


@dataclass
class DeckPlan:
    title: str
    subtitle: str
    template: str
    provenance: DeliverableProvenance
    theme: str | dict[str, Any] | None
    brand: dict[str, Any] | None
    raw_sections: list[dict[str, Any]]
    tables: list[dict[str, Any]]
    images: dict[int, bytes]
    custom_fonts: list[tuple[str, bytes]] | None
    include_provenance_slide: bool
    kicker: str
    skip_cover: bool
    sections: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def __post_init__(self) -> None:
        for index, raw_section in enumerate(self.raw_sections):
            section = _normalize_pptx_section(raw_section)
            self._check_has_content(index, section)
            self.sections.append(section)
        if self.total_slides <= 0:
            raise ValueError("presentation must contain at least one slide")

    def _check_has_content(self, index: int, section: dict[str, Any]) -> None:
        if (
            section["layout_low"] == "section"
            or section["clone_slide"] is not None
            or any(section[name] for name in _CONTENT_FIELDS)
            or index in self.images
        ):
            return
        raise ValueError(
            f"slide section {index + 1} ('{section['heading']}') has no content; provide at least one of: "
            "bullets, text, metrics, table, chart, columns, icon_items, steps, image, callout, clone_slide, "
            "or layout='section'"
        )

    @property
    def omit_cover(self) -> bool:
        return bool(self.skip_cover) or (bool(self.sections) and self.sections[0]["clone_slide"] == 0)

    @property
    def total_slides(self) -> int:
        return (
            (0 if self.omit_cover else 1)
            + len(self.sections)
            + len(self.tables)
            + (1 if self.include_provenance_slide else 0)
        )

    @property
    def date_label(self) -> str:
        return str(self.provenance.generated_at or "").split("T")[0] or "Conclave"

    @property
    def footer(self) -> str:
        return f"CONCLAVE VERIFIED · {self.date_label}"

    @property
    def cover_kicker(self) -> str:
        memo = self.template == "ic_memo_pptx"
        return (self.kicker or ("INVESTMENT COMMITTEE MEMORANDUM" if memo else "EXECUTIVE BRIEFING")).strip()

    @property
    def cover_notes(self) -> str:
        prov = self.provenance
        return "\n".join(
            [
                f"Conclave Provenance — {prov.watermark}",
                f"Space: {prov.space_id} (Epoch {prov.epoch})",
                f"Task: {prov.task_id} · Root: {prov.root_task_id}",
                f"Generated (UTC): {prov.generated_at}",
                *([f"Sources: {', '.join(prov.sources[:12])}"] if prov.sources else []),
            ]
        )


def table_section(table: dict[str, Any]) -> dict[str, Any]:
    """The slide section of a table that was given outside the sections."""
    return {
        "heading": str(table.get("name") or table.get("heading") or table.get("title") or "Key Metrics"),
        "kicker": str(table.get("kicker") or "DATA SUMMARY"),
        "subtitle": str(table.get("subtitle") or ""),
        "table": table,
    }


def last_media_number(part_names: Iterable[str]) -> int:
    """The highest number a picture made here already has in the package."""
    pattern = re.compile(
        r"ppt/media/(?:chart|slide_img|corp_icon_)(\d+)\.(?:png|jpe?g|svg|gif)", re.IGNORECASE
    )
    return max((int(m.group(1)) for name in part_names if (m := pattern.fullmatch(name))), default=0)
