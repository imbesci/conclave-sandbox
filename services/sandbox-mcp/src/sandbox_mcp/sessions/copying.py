from __future__ import annotations

import asyncio
import contextlib
import logging
import posixpath
import shlex

from conclave_mcp_kit.guard import Call

from sandbox_mcp.backends import safe_user_path
from sandbox_mcp.sessions.models import SessionLease
from sandbox_mcp.sessions.settings import _S3_CONCURRENCY, MAX_SEED_PATHS, SHA256
from sandbox_mcp.snapshots.digests import SnapshotMissing, new_blob_nonce
from sandbox_mcp.store.states import OPEN

log = logging.getLogger("conclave.sandbox.sessions")


class WorkspaceCopying:
    async def seed_from_parent(self, call: Call, held: SessionLease, paths: list[str]) -> dict:
        """Copy named files, as last saved, from the lead's working folder into this subagent's.

        All of them or none, over whatever the subagent had under the same names. The subagent gets copies of its own, so
        closing either session leaves the other's files alone. It may have them only if its person may see everything that
        ever entered the lead's session, all of which counts as having entered this one before the first byte does.
        """
        sess = held.session
        parent_key = held.scope.get("parent_scope_key")
        if sess["session_kind"] != "sub" or not parent_key:
            raise PermissionError("only a subagent can copy files from its lead's session")
        parent = await self.store.find(parent_key)
        got, parent_id, seq = await self._copy_saved(
            call, held, parent, paths, "seed_from_parent", "your lead"
        )
        await self.store.set_seed(held.session_id, parent_id, seq)
        sess.update(parent_session_id=parent_id, seed_seq=seq)
        await self._lifecycle(
            sess,
            "sandbox.seeded",
            call=call,
            sandbox_id=held.sandbox_id,
            parent_session_id=parent_id,
            detail={**got.pop("counts"), "seed_seq": seq},
        )
        return {**got, "seed_seq": seq}

    async def copy_from_subagent(
        self, call: Call, held: SessionLease, task_id: str, paths: list[str], into: str
    ) -> dict:
        """The other way round: copy named files, as last saved, from one of this run's subagents into the lead's folder
        ``into``. The same rules hold, so everything that ever entered the subagent's session counts as having entered the
        lead's."""
        sess = held.session
        if sess["session_kind"] == "sub" or call.claims.task_id != call.claims.root_task:
            raise PermissionError("only a lead can copy files from its subagents")
        source = await self.store.find(f"sub:{task_id}")
        if source and (source["session_kind"], source["root_task_id"]) != ("sub", call.claims.root_task):
            source = None
        got, source_id, seq = await self._copy_saved(
            call, held, source, paths, "copy_from_subagent", "that subagent", into=safe_user_path(into)
        )
        await self._lifecycle(
            sess,
            "sandbox.collected",
            call=call,
            sandbox_id=held.sandbox_id,
            detail={
                **got.pop("counts"),
                "from_task_id": task_id,
                "from_session_id": source_id,
                "save_seq": seq,
            },
        )
        return got

    async def _choose_saved_copy(
        self, call: Call, held: SessionLease, parent: dict | None, whose: str, wanted, nothing, hold
    ):
        info = await self.store.save_info(parent["session_id"]) if hold else None
        parent = await self.store.session(parent["session_id"])
        if not info or not parent or parent["state"] not in OPEN:
            raise FileNotFoundError(nothing)
        parent_labels = list(parent["label_ids"])
        scope = await self.core.sandbox_scope(call.claims.task_id, parent_labels)
        if not scope.get("allowed"):
            raise PermissionError(f"{whose}'s session holds data this task may not read")
        missing = [p for p in wanted if not info.snapshot_manifest.get(p)]
        if missing:
            raise FileNotFoundError(f"not among {whose}'s saved files: {', '.join(missing[:10])}")
        specs = [self._seed_spec(p, info.snapshot_manifest[p], whose) for p in wanted]

        await self.taint(call, held, parent_labels)
        await self.store.copy_inputs(parent["session_id"], held.session_id)
        return parent, info, specs

    async def _copy_blobs_to_room(
        self, held: SessionLease, parent: dict | None, sess, nothing, info, specs
    ) -> None:
        space, epoch = str(sess["space_id"]), int(sess["epoch"])
        copies: dict[str, str] = {}
        copy_jobs: list[tuple[str, str, str, str, int]] = []
        blobs_to_register: list[tuple[str, str, int]] = []
        for spec in specs:
            path, sha = spec["path"], spec["sha256"]
            if sha not in copies:
                source = self._blob_uri(parent, info.snapshot_manifest[path])
                copy_uri = self.snapshots.blob_place(
                    space, epoch, held.session_id, sha, nonce=new_blob_nonce()
                )
                copies[sha] = copy_uri
                size_b = max(0, spec["bytes"])
                blobs_to_register.append((sha, copy_uri, size_b))
                copy_jobs.append((path, sha, source, copy_uri, size_b))
            spec["uri"] = copies[sha]

        if blobs_to_register:
            await self.store.register_blobs(held.session_id, blobs_to_register)

        copy_sem = asyncio.Semaphore(_S3_CONCURRENCY)

        async def _copy_one(path: str, sha: str, source: str, copy_uri: str, expected_bytes: int) -> str:
            async with copy_sem:
                try:
                    await self._retry(
                        lambda s=source, c=copy_uri, h=sha, b=expected_bytes: self.snapshots.copy(
                            s, c, space, h, b
                        )
                    )
                except SnapshotMissing as exc:
                    raise FileNotFoundError(f"{path} is no longer in storage") from exc
                return copy_uri

        copy_tasks = [asyncio.create_task(_copy_one(p, h, s, c, b)) for p, h, s, c, b in copy_jobs]
        try:
            copied_uris = list(await asyncio.gather(*copy_tasks))
        except BaseException:
            for task in copy_tasks:
                if not task.done():
                    task.cancel()
            await asyncio.gather(*copy_tasks, return_exceptions=True)
            raise
        if copied_uris:
            await self.store.mark_blobs_uploaded(held.session_id, copied_uris)

        still = await self.store.session(parent["session_id"])
        if not still or still["state"] not in OPEN:
            raise FileNotFoundError(nothing)

    async def _copy_saved(
        self,
        call: Call,
        held: SessionLease,
        parent: dict | None,
        paths: list[str],
        tool: str,
        whose: str,
        *,
        into: str = "",
    ) -> tuple[dict, str, int]:
        """What both ways share. ``parent`` is the session the files come from, and ``whose`` it is, as the caller is told.
        Gives the result, that session's id, and the save the files are from."""
        sess = held.session
        if not isinstance(paths, list) or not paths or len(paths) > MAX_SEED_PATHS:
            raise ValueError(f"name between 1 and {MAX_SEED_PATHS} files")
        wanted = list(dict.fromkeys(safe_user_path(str(p)) for p in paths))

        nothing = f"{whose} has no saved files to copy"
        if not parent or (parent["space_id"], parent["epoch"]) != (sess["space_id"], sess["epoch"]):
            raise FileNotFoundError(nothing)
        [status] = await self.core.check_sandbox_scopes([self._scope_ref(parent)])
        if not status.get("alive") or int(status.get("reset_marker") or 0) > int(parent["reset_marker"] or 0):
            raise FileNotFoundError(nothing)

        async with self._hold_saved(parent["session_id"], call.claims.task_id, tool, whose) as hold:
            parent, info, specs = await self._choose_saved_copy(
                call, held, parent, whose, wanted, nothing, hold
            )

            await self._copy_blobs_to_room(held, parent, sess, nothing, info, specs)

        if into:
            specs = [{**s, "path": posixpath.normpath(posixpath.join(into, s["path"]))} for s in specs]
        await self._place_all(held, specs)
        report = await self.save_workspace(held, interim=False, own_paths={s["path"] for s in specs})
        labels = await self.sync_reads(call, held)
        size = sum(max(0, s["bytes"]) for s in specs)
        got = {
            "labels": labels,
            "save": report,
            "files": [{"path": s["path"], "bytes": s["bytes"], "sha256": s["sha256"]} for s in specs],
            "counts": {"files": len(specs), "bytes": size, "save_state": report.state},
        }
        return got, parent["session_id"], info.save_seq

    def _seed_spec(self, path: str, meta: object, whose: str) -> dict:
        """One of the source's manifest entries, not yet with an address. Raises if the entry can't be right."""
        spec = None
        if isinstance(meta, dict):
            with contextlib.suppress(KeyError, TypeError, ValueError, OverflowError):
                spec = self._file_spec(path, meta, "")
        if (
            not spec
            or not SHA256.fullmatch(spec["sha256"])
            or (meta.get("bytes") is not None and spec["bytes"] < 0)
        ):
            raise ValueError(f"{whose}'s saved record of {path} is damaged; it has to be saved again")
        return spec

    async def _place_all(self, held: SessionLease, specs: list[dict]) -> None:
        """Write every file into ``/work``. If one doesn't make it, take the others out again and raise."""
        placed: list[str] = []
        try:
            placed, gone = await self._place_files(held.handle, specs)
            if not gone:
                return
            problem: Exception = RuntimeError(f"could not copy {', '.join(gone[:10])}; try again")
        except Exception as exc:
            problem = exc
        try:
            await self._unplace(held, specs, set(placed))
        except Exception as exc:
            log.warning("session %s may hold part of what it was to copy: %s", held.session_id, exc)
            raise RuntimeError(f"{problem} (some of the files may be in your folder already)") from problem
        raise problem

    async def _unplace(self, held: SessionLease, specs: list[dict], placed: set[str]) -> None:
        """Put back what this session had saved under the names that were written, and delete what is new."""
        info = await self.store.save_info(held.session_id)
        own = info.snapshot_manifest if info else {}
        put_back: list[dict] = []
        delete: list[str] = []
        for spec in specs:
            path = spec["path"]
            if path not in placed:
                there = await self.backend.hash_work_file(
                    held.handle,
                    path,
                    expected_size=spec["bytes"],
                    expected_mtime_ns=spec["mtime_ns"],
                    max_bytes=self.limits.snapshot_max_file_bytes,
                )
                if not there or there["sha256"] != spec["sha256"]:
                    continue
            if path in own:
                put_back.append(self._file_spec(path, own[path], self._blob_uri(held.session, own[path])))
            else:
                delete.append(path)
        if delete:
            names = " ".join(shlex.quote(f"./{p}") for p in delete)
            r = await self.backend.run(held.handle, f"rm -f -- {names}", timeout=30)
            if r.exit_code != 0:
                raise RuntimeError(r.stderr.strip()[-300:])
        if put_back:
            _, gone = await self._place_files(held.handle, put_back)
            if gone:
                raise RuntimeError(f"no saved copy of {', '.join(gone[:10])}")
