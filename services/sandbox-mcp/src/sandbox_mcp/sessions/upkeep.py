from __future__ import annotations

import asyncio
import contextlib
import logging

from sandbox_mcp.sessions.heartbeats import Heartbeats
from sandbox_mcp.sessions.settings import _S3_CONCURRENCY
from sandbox_mcp.sessions.warm_pool import WarmPool

log = logging.getLogger("conclave.sandbox.sessions")


class Upkeep(Heartbeats, WarmPool):
    async def _settle_stuck_sessions(self, summary: dict):
        await self.store.drop_dead_leases()

        hb = await self.heartbeat_once()
        hb_healthy: set[str] = set(hb.get("healthy_ids") or ())
        hb_unknown: set[str] = set(hb.get("unknown_ids") or ())
        summary["lost"].extend(hb["lost"])
        summary["destroyed"].extend(hb["destroyed"])
        summary["errors"].extend(hb["errors"])

        for sess in await self.store.stuck_switches():
            try:
                pending_uri = sess.get("snapshot_pending")
                if pending_uri:
                    try:
                        await self.snapshots.delete(pending_uri)
                    except Exception:
                        with contextlib.suppress(Exception):
                            await self.snapshots.retire(pending_uri)
                        await self.store.register_manifest(sess["session_id"], pending_uri, 0)
                if sess["state"] == "saving" and sess.get("sandbox_id"):
                    sbid_stuck = str(sess["sandbox_id"])
                    if sbid_stuck in hb_healthy:
                        health = "healthy"
                    elif sbid_stuck in hb_unknown:
                        health = "unknown"
                    else:
                        sb = await self.store.sandbox(sbid_stuck)
                        health = (await self._sandbox_healthy(sb))[0] if (sb and sb.get("handle")) else "dead"
                    if health == "healthy" or (
                        health == "unknown"
                        and (sbid_stuck in hb_unknown or not await self._handle_unknown_health(sbid_stuck))
                    ):
                        await self.store.save_failed(
                            sess["session_id"],
                            str(sess.get("switch_by") or ""),
                            error="previous save timed out",
                            state=str(sess.get("save_state") or "failed"),
                        )
                        continue
                await self.store.lose_sandbox(
                    sess["session_id"],
                    self._lost_sandbox_notice(sess),
                    sandbox_id=sess.get("sandbox_id"),
                )
            except Exception as exc:
                summary["errors"].append(f"stuck:{sess['session_id']}:{exc}")

        for row in await self.store.half_closed():
            try:
                await self._finalize_closed(row)
            except Exception as exc:
                summary["errors"].append(f"closing:{row['session_id']}:{exc}")

        try:
            summary["reported"] = await self._report_waiting()
        except Exception as exc:
            summary["errors"].append(f"audit:{exc!r}")

        open_rows = await self.store.open_sessions()
        for i in range(0, len(open_rows), 200):
            batch = open_rows[i : i + 200]
            try:
                checked = await self.core.check_sandbox_scopes([self._scope_ref(r) for r in batch])
            except Exception as exc:
                summary["errors"].append(f"scopes:{exc}")
                break
            for sess, status in zip(batch, checked, strict=False):
                if not status.get("alive"):
                    await self.close_session(sess["session_id"], "ended")
                    summary["closed_scopes"].append(sess["session_id"])
                elif int(status.get("reset_marker") or 0) > int(sess.get("reset_marker") or 0):
                    await self.close_session(sess["session_id"], "reset")
                    summary["closed_scopes"].append(sess["session_id"])
                elif status.get("running") is False and sess["state"] != "stopped":
                    try:
                        if await self._put_away(sess):
                            summary["stopped_idle"].append(sess["session_id"])
                    except Exception as exc:
                        summary["errors"].append(f"ended:{sess['session_id']}:{exc}")
        return hb_healthy, hb_unknown

    async def _stop_unused_sandboxes(self, summary: dict, hb_healthy: set[str]) -> None:
        for sess in await self.store.unused(self.limits):
            sid = sess["session_id"]
            sbid = str(sess.get("sandbox_id") or "")
            try:
                if sess["session_kind"] == "run":
                    await self.close_session(sid, "idle")
                    summary["stopped_idle"].append(sid)
                    continue
                sb = await self.store.sandbox(sbid) if sbid else None
                if sb and sb.get("handle") and not sess.get("too_old") and not sess.get("job_over"):
                    running = await self.backend.jobs_running(sb["handle"])
                    if running != bool(sess.get("has_jobs")):
                        await self.store.set_jobs(sid, running)
                    if running:
                        continue
                claimed = await self.store.begin_stop(sid, self.holder, self.limits.switch_seconds)
                if claimed and await self._finish_stop(
                    claimed, force_age=bool(sess.get("too_old")), already_healthy=(sbid in hb_healthy)
                ):
                    summary["stopped_idle"].append(sid)
            except Exception as exc:
                summary["errors"].append(f"idle:{sid}:{exc}")

        for sess in await self.store.expired(self.limits):
            try:
                await self.close_session(sess["session_id"], "expired")
                summary["expired"].append(sess["session_id"])
            except Exception as exc:
                summary["errors"].append(f"expired:{sess['session_id']}:{exc}")

        for sb in await self.store.without_session():
            try:
                if sb.get("space_id") is not None and sb.get("epoch") is not None:
                    ep = await self.core.epoch(sb["space_id"], sb["epoch"], max_age=0)
                    if ep.ended:
                        await self._destroy_box(
                            sb["sandbox_id"],
                            sb.get("handle") or self.backend.handle_for(sb["sandbox_id"]),
                        )
                        summary["destroyed"].append(sb["sandbox_id"])
            except Exception as exc:
                summary["errors"].append(f"legacy:{sb['sandbox_id']}:{exc}")

    async def _delete_expired_work(self, summary: dict) -> None:
        seen_destroy: set[str] = set()
        for sb in [
            *(await self.store.surplus_clean(self.limits)),
            *(await self.store.to_destroy(self.limits)),
        ]:
            sbid = sb["sandbox_id"]
            if sbid in seen_destroy:
                continue
            seen_destroy.add(sbid)
            try:
                handle = sb.get("handle") or self.backend.handle_for(sbid)
                if await self._destroy_box(sbid, handle):
                    summary["destroyed"].append(sbid)
            except Exception as exc:
                summary["errors"].append(f"destroy:{sbid}:{exc}")

        try:
            gc_blobs = await self.store.claim_gc_blobs(self.limits.blob_gc_seconds)
            if gc_blobs:
                blob_by_uri = {b.uri: b for b in gc_blobs}
                del_uris, fail_blobs = await self.snapshots.delete_many([b.uri for b in gc_blobs])
                if del_uris:
                    await self.store.delete_blob_records([(blob_by_uri[u].session_id, u) for u in del_uris])
                    summary["gc_blobs"].extend(blob_by_uri[u].sha256 for u in del_uris)
                if fail_blobs:
                    retire_sem = asyncio.Semaphore(_S3_CONCURRENCY)

                    async def _retire_blob(u: str, exc: Exception) -> None:
                        async with retire_sem:
                            with contextlib.suppress(Exception):
                                await self.snapshots.retire(u)
                        b_rec = blob_by_uri[u]
                        summary["errors"].append(f"gc_blob:{b_rec.sha256[:12]}:{exc}")

                    await asyncio.gather(*(_retire_blob(u, exc) for u, exc in fail_blobs))
        except Exception as exc:
            summary["errors"].append(f"gc_blobs:{exc}")

        try:
            gc_mans = await self.store.gc_manifests(self.limits.blob_gc_seconds)
            if gc_mans:
                man_by_uri = {m.uri: m for m in gc_mans}
                del_m_uris, fail_mans = await self.snapshots.delete_many([m.uri for m in gc_mans])
                if del_m_uris:
                    await self.store.delete_manifest_records(
                        [(man_by_uri[u].session_id, u) for u in del_m_uris]
                    )
                    summary["gc_manifests"].extend(del_m_uris)
                if fail_mans:
                    retire_sem = asyncio.Semaphore(_S3_CONCURRENCY)

                    async def _retire_man(u: str, exc: Exception) -> None:
                        async with retire_sem:
                            with contextlib.suppress(Exception):
                                await self.snapshots.retire(u)
                        summary["errors"].append(f"gc_manifest:{exc}")

                    await asyncio.gather(*(_retire_man(u, exc) for u, exc in fail_mans))
        except Exception as exc:
            summary["errors"].append(f"gc_manifests:{exc}")

    async def _clean_up_storage(self, summary: dict, hb_healthy: set[str]) -> None:
        await self._stop_unused_sandboxes(summary, hb_healthy)

        await self._delete_expired_work(summary)

    async def upkeep_once(self) -> dict:
        """One clean-up, blob/manifest GC, liveness check, and warm-pool pass (one replica at a time)."""
        summary: dict = {
            "skipped": False,
            "closed_scopes": [],
            "stopped_idle": [],
            "expired": [],
            "destroyed": [],
            "warmed": [],
            "lost": [],
            "gc_blobs": [],
            "gc_manifests": [],
            "reported": 0,
            "errors": [],
        }
        async with self.store.only_one() as mine:
            if not mine:
                summary["skipped"] = True
                return summary
            async with self.store.one_connection():
                hb_healthy, hb_unknown = await self._settle_stuck_sessions(summary)

                for sess in await self.store.running_unleased():
                    sid = sess["session_id"]
                    sbid = str(sess.get("sandbox_id") or "")
                    handle = sess.get("handle") or {}
                    try:
                        if sbid and sbid in hb_unknown:
                            continue
                        if not (sbid and sbid in hb_healthy):
                            health, _ = await self._sandbox_healthy(
                                {
                                    "sandbox_id": sbid or None,
                                    "handle": handle,
                                    "workspace_mark": sess.get("workspace_mark") or "",
                                }
                            )
                            if health == "unknown":
                                if not await self._handle_unknown_health(sbid or None):
                                    summary["errors"].append(f"liveness:{sid}:unknown")
                                    continue
                                health = "dead"
                            if health != "healthy":
                                if await self.store.lose_sandbox(
                                    sid, self._lost_sandbox_notice(sess), sandbox_id=sbid or None
                                ):
                                    if sbid:
                                        with contextlib.suppress(Exception):
                                            await self._destroy_box(
                                                sbid, handle or self.backend.handle_for(sbid)
                                            )
                                    summary["lost"].append(sid)
                                continue
                            if sbid:
                                hb_healthy.add(sbid)
                        if sess.get("has_jobs"):
                            running = await self.backend.jobs_running(handle)
                            if running != bool(sess.get("has_jobs")):
                                await self.store.set_jobs(sid, running)
                            await self.save_workspace(sess, handle=handle, interim=running)
                    except Exception as exc:
                        summary["errors"].append(f"liveness:{sid}:{exc}")

                await self._clean_up_storage(summary, hb_healthy)

                warmed, warm_errs = await self._refill_warm_pool()
                summary["warmed"].extend(warmed)
                summary["errors"].extend(warm_errs)
        return summary

    async def sweep_leftovers(self) -> list[str]:
        """Destroy any backend sandboxes (folders, containers, claims) not tracked as live in Postgres."""
        swept: list[str] = []
        async with self.store.only_one() as mine:
            if not mine:
                return swept
            async with self.store.one_connection():
                live = await self.store.live_sandbox_ids()
                for sbx_id, handle in await self.backend.list_sandboxes():
                    if sbx_id in live:
                        continue
                    try:
                        await self.backend.destroy(handle)
                        swept.append(sbx_id)
                    except Exception as exc:
                        log.warning("leftover sweep failed for %s: %s", sbx_id, exc)
        return swept

    async def upkeep_loop(self) -> None:
        try:
            await self.sweep_leftovers()
        except asyncio.CancelledError:
            raise
        except Exception as exc:
            log.warning("startup leftover sweep failed: %s", exc)
        while True:
            try:
                await self.upkeep_once()
            except asyncio.CancelledError:
                raise
            except Exception as exc:
                log.warning("upkeep round failed: %s", exc)
            await asyncio.sleep(max(0.2, self.limits.upkeep_seconds))
