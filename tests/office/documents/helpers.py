"""Unit tests for Extend-HQ Office processors (Word extend-pages, Excel duke-sheets, PowerPoint extend-slides)."""

from __future__ import annotations

from sandbox_mcp.office.provenance import DeliverableProvenance


def _prov() -> DeliverableProvenance:
    return DeliverableProvenance(
        space_id="sp_credit",
        epoch=3,
        task_id="task_123",
        root_task_id="task_root",
        sources=["store1:exp-northwind", "docs:doc-northwind-review"],
    )
