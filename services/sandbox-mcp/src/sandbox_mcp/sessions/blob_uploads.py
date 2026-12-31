from __future__ import annotations

import asyncio
from collections.abc import Awaitable, Callable

from sandbox_mcp.backends.base.limits import SMALL_FILE_BYTES
from sandbox_mcp.sessions.settings import _S3_CONCURRENCY
from sandbox_mcp.snapshots.digests import new_blob_nonce


class BlobUploads:
    async def _upload_new_blobs(
        self,
        on_progress: Callable[[], Awaitable[None]] | None,
        session_id,
        box_handle,
        space_id,
        epoch,
        known: dict[str, dict],
        unstable_set: set[str],
        new_files: dict[str, dict],
        to_include: dict[str, dict],
    ):
        shas_needed = sorted({e["sha256"] for e in to_include.values()})
        already = await self.store.existing_blobs(session_id, shas_needed)
        if already:
            head_sem = asyncio.Semaphore(_S3_CONCURRENCY)

            async def _check_exists(
                sha_k: str, uri_k: str, sem: asyncio.Semaphore = head_sem
            ) -> tuple[str, str, bool]:
                async with sem:
                    try:
                        return sha_k, uri_k, bool(await self.snapshots.exists(uri_k))
                    except Exception:
                        return sha_k, uri_k, False

            vanished_uris: list[str] = []
            for sha_k, uri_k, present in await asyncio.gather(
                *(_check_exists(sha, existing_uri) for sha, existing_uri in list(already.items()))
            ):
                if not present:
                    vanished_uris.append(uri_k)
                    already.pop(sha_k, None)
            if vanished_uris:
                await self.store.invalidate_blobs(session_id, vanished_uris)

        by_sha: dict[str, list[dict]] = {}
        for entry in to_include.values():
            if entry["sha256"] not in already:
                by_sha.setdefault(entry["sha256"], []).append(entry)

        uploaded_blobs = 0
        storage_errors: dict[str, str] = {}
        small_specs: list[dict] = []
        large_specs: list[tuple[str, list[dict], dict, str]] = []
        sha_uris: dict[str, str] = {}
        blobs_to_register: list[tuple[str, str, int]] = []
        for sha, entries in by_sha.items():
            rep = entries[0]
            nonce = new_blob_nonce()
            blob_uri = self.snapshots.blob_place(space_id, epoch, session_id, sha, nonce=nonce)
            blobs_to_register.append((sha, blob_uri, int(rep["bytes"])))
            sha_uris[sha] = blob_uri
            if int(rep["bytes"]) <= SMALL_FILE_BYTES:
                small_specs.append({**rep, "sha256": sha, "uri": blob_uri})
            else:
                large_specs.append((sha, entries, rep, blob_uri))
        if blobs_to_register:
            await self.store.register_blobs(session_id, blobs_to_register)

        if small_specs:
            batch_outcomes = await self.backend.upload_work_files_batch(
                box_handle,
                small_specs,
                max_bytes=self.limits.snapshot_max_file_bytes,
                snapshots=self.snapshots,
                space=space_id,
                on_progress=on_progress,
                retry=self._retry,
            )
            uploaded_small_uris: list[str] = []
            for spec in small_specs:
                sha = spec["sha256"]
                entries = by_sha[sha]
                blob_uri = sha_uris[sha]
                outcome, detail = batch_outcomes.get(sha, ("unstable", "missing from batch"))
                if outcome == "ok":
                    uploaded_small_uris.append(blob_uri)
                    already[sha] = blob_uri
                    uploaded_blobs += 1
                elif outcome == "unstable":
                    for e in entries:
                        unstable_set.add(e["path"])
                        if e["path"] in known:
                            new_files[e["path"]] = known[e["path"]]
                else:
                    err_s = detail or "storage error"
                    for e in entries:
                        storage_errors[e["path"]] = err_s
            if uploaded_small_uris:
                await self.store.mark_blobs_uploaded(session_id, uploaded_small_uris)

        for sha, entries, rep, blob_uri in large_specs:
            try:
                ok = await self._retry(
                    lambda r=rep, u=blob_uri, s=sha, sp=space_id: self.backend.upload_work_file(
                        box_handle,
                        r["path"],
                        expected_sha=s,
                        expected_size=int(r["bytes"]),
                        expected_mtime_ns=int(r["mtime_ns"]),
                        max_bytes=self.limits.snapshot_max_file_bytes,
                        snapshots=self.snapshots,
                        uri=u,
                        space=sp,
                        on_progress=on_progress,
                    )
                )
            except Exception as exc:
                err_s = str(exc)[:200] or type(exc).__name__
                for e in entries:
                    storage_errors[e["path"]] = err_s
                continue
            if not ok:
                for e in entries:
                    unstable_set.add(e["path"])
                    if e["path"] in known:
                        new_files[e["path"]] = known[e["path"]]
                continue
            await self.store.mark_blob_uploaded(session_id, blob_uri)
            already[sha] = blob_uri
            uploaded_blobs += 1
        return already, uploaded_blobs, storage_errors

    def _choose_files_to_save(
        self,
        known: dict[str, dict],
        unstable_set: set[str],
        scan,
        over_limit_reasons: dict[str, str],
        hashed_changed: list[dict],
    ):
        new_files: dict[str, dict] = dict(scan["unchanged"])
        for p in unstable_set:
            if p in known:
                new_files[p] = known[p]

        total_bytes = sum(int(m["bytes"]) for m in new_files.values())
        to_include: dict[str, dict] = {}
        for entry in sorted(hashed_changed, key=lambda e: (int(e["bytes"]), str(e["path"]))):
            p = entry["path"]
            sz = int(entry["bytes"])
            if total_bytes + sz > self.limits.snapshot_max_bytes:
                over_limit_reasons[p] = (
                    f"exceeds {self.limits.snapshot_max_bytes // 1_000_000} MB workspace save limit"
                )
                continue
            to_include[p] = entry
            total_bytes += sz
        return new_files, to_include

    def _drop_unstored_files(
        self,
        unstable_set: set[str],
        new_files: dict[str, dict],
        to_include: dict[str, dict],
        already,
        storage_errors,
    ) -> None:
        for p, entry in to_include.items():
            if p in storage_errors or p in unstable_set:
                continue
            if entry["sha256"] in already:
                item_meta: dict = {
                    "sha256": entry["sha256"],
                    "bytes": int(entry["bytes"]),
                    "mtime_ns": int(entry["mtime_ns"]),
                    "mode": int(entry["mode"]),
                }
                b_nonce = self.snapshots.blob_nonce_from_uri(already[entry["sha256"]])
                if b_nonce:
                    item_meta["nonce"] = b_nonce
                new_files[p] = item_meta
