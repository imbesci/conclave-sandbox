from __future__ import annotations

from sandbox_mcp.sessions.models import SessionLease


def _update_held_lease(
    new_files: dict[str, dict],
    held_lease: SessionLease | None,
    unsaved_final,
    save_state,
    save_error,
    manifest_uri,
    manifest_sha,
    total_manifest_bytes,
    committed_seq,
) -> None:
    if held_lease is not None:
        held_lease.session.update(
            {
                "save_seq": committed_seq,
                "save_state": save_state,
                "save_error": save_error,
                "unsaved_files": unsaved_final,
                "snapshot_uri": manifest_uri,
                "snapshot_sha": manifest_sha,
                "snapshot_bytes": total_manifest_bytes,
                "snapshot_files": len(new_files),
                "snapshot_manifest": new_files,
            }
        )
