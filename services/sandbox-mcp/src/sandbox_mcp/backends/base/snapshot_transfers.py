from __future__ import annotations

from sandbox_mcp.backends.base.snapshot_restores import SnapshotRestores
from sandbox_mcp.backends.base.snapshot_uploads import SnapshotUploads


class SnapshotTransfers(SnapshotUploads, SnapshotRestores):
    pass
