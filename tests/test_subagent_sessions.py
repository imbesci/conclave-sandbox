"""Subagents' own Python sessions: apart from their lead's, seeded on request, within limits, and on the record."""

from __future__ import annotations

import asyncio
import hashlib
import json
import os
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import urlparse

import httpx
import psycopg
import pytest
from sandbox_mcp import sessions, store
from sandbox_mcp.config import Limits

from tests.conftest import _fresh_db
from tests.test_sessions import (  # noqa: F401
    _artifact,
    _call,
    _labels,
    _new_room,
    _new_task,
    _payload,
    _text,
    custom_sandbox,
)

SEEN = "('df' in globals(), __import__('os').path.exists('work.txt'))"


@pytest.fixture
def env(core, stack, world, custom_sandbox):  # noqa: F811
    """One sandbox server of our own, and short names for what a run does."""

    class Env:
        def start(self, **limits):
            limits = {"pool_size": 0, "max_total": 12, "max_per_person": 8, "queue_wait": 1.0, **limits}
            self.served, self.mgr, self.backend, self.snaps, self.db_url = custom_sandbox(limits=Limits(**limits))
            self.core_url = stack["session"].url
            self.room = _new_room(core, self.core_url)
            return self

        def lead(self, room=None, who="ana"):
            return _new_task(core, self.core_url, room or self.room, who)

        def sub(self, parent):
            r = core.post(f"{self.core_url}/v1/tasks", json={"agent_role": "analyst", "parent_task_id": parent})
            r.raise_for_status()
            return r.json()["task_id"]

        async def call(self, task, name, **args):
            return await _call(core, stack["broker"].url, self.served.url, task, name, args)

        async def ok(self, task, name, **args):
            r = await self.call(task, name, **args)
            assert not r.is_error, _text(r)
            return _payload(r)

        async def python(self, task, code):
            got = await self.ok(task, "python", code=code)
            assert got["exit_code"] == 0, got
            return got

        def finish(self, task, status="done"):
            core.post(f"{self.core_url}/v1/tasks/{task}/status", json={"status": status}).raise_for_status()

        async def session(self, session_id):
            return await self.mgr.store.session(session_id)

        async def blobs(self, session_id):
            rows = await self.mgr.store.all("select uri from sandbox_object where session_id = %s and kind = 'blob'", session_id)
            return {Path(urlparse(r["uri"]).path) for r in rows}

        def manifest(self, sess):
            return Path(urlparse(sess["snapshot_uri"]).path)

        def details(self, task):
            r = core.get(f"{self.core_url}/v1/tasks/{task}/details", params={"viewer": "ana"})
            r.raise_for_status()
            return r.json()

        def events(self, task):
            """What core has on record for one task: (event, session, sandbox)."""
            found = self.details(task)["sandbox_events"]
            return [(e["event_kind"], e["session_id"], e["sandbox_id"]) for e in found if e["task_id"] == task]

        def reset(self):
            r = core.post(f"{self.core_url}/v1/spaces/{self.room}/python-session/reset", json={"actor": "ana"})
            r.raise_for_status()

    return Env()


# --- Apart from the lead and from each other --------------------------------------------------------------------------


async def test_siblings_work_at_once_without_seeing_or_overwriting_anybody(env):
    env.start()
    root = env.lead()
    one, two = env.sub(root), env.sub(root)
    top = await env.python(root, "df = 'lead'\nopen('work.txt', 'w').write('lead')")
    work = "import time\nbefore = {seen}\ndf = '{me}'\nopen('work.txt', 'w').write('{me}')\ntime.sleep(1)\n(before, df, open('work.txt').read())"
    a, b, again = await asyncio.gather(
        env.python(one, work.format(seen=SEEN, me="one")),
        env.python(two, work.format(seen=SEEN, me="two")),
        env.python(root, "(df, open('work.txt').read())"),
    )
    assert a["result"] == "((False, False), 'one', 'one')" and b["result"] == "((False, False), 'two', 'two')"
    assert again["result"] == "('lead', 'lead')"
    assert len({r["session_id"] for r in (top, a, b)}) == len({r["sandbox_id"] for r in (top, a, b)}) == 3

    rows = {task: await env.session(r["session_id"]) for task, r in ((root, top), (one, a), (two, b))}
    assert [rows[t]["scope_key"] for t in (one, two)] == [f"sub:{one}", f"sub:{two}"]
    assert [rows[t]["session_kind"] for t in (root, one, two)] == ["conversation", "sub", "sub"]
    assert [rows[t]["owner_task_id"] for t in (root, one, two)] == [None, one, two]
    # A second step of the same subagent comes back to its own session.
    assert (await env.python(one, "df"))["result"] == "one"


async def test_a_subagent_cannot_reset_or_release(env):
    env.start()
    sub = env.sub(env.lead())
    got = await env.python(sub, "df = 1")
    call = SimpleNamespace(claims=SimpleNamespace(task_id=sub), scope=None)
    # The broker gives no token for these; the sandbox refuses them by itself too.
    for reason in ("reset", "release"):
        with pytest.raises(PermissionError, match="ends with its task"):
            await env.mgr.reset(call, reason)
    assert (await env.python(sub, "df"))["session_id"] == got["session_id"]


# --- Copies of the lead's files ---------------------------------------------------------------------------------------


async def test_named_files_come_across_with_their_labels_and_sources(env, core, world):
    env.start()
    epoch = core.get(f"{env.core_url}/v1/spaces/{env.room}").json()["current_epoch"]
    art = await _artifact(core, env.core_url, env.room, epoch, [world["credit"]], "book.csv", b"issuer,amt\nNorthwind,50\n")
    # The files are from an earlier question; the subagent belongs to a later one, which has read nothing yet.
    earlier = env.lead()
    sub = env.sub(env.lead())
    await env.ok(earlier, "load_data", artifact_id=art)
    top = await env.python(earlier, "import os; os.makedirs('out')\nopen('out/total.txt','w').write('50')\nopen('private.txt','w').write('no')")

    clean = await env.call(sub, "python", code=SEEN)
    assert world["credit"] not in _labels(clean)
    r = await env.call(sub, "seed_from_parent", paths=["data/book.csv", "out/total.txt", "out/total.txt"])
    assert not r.is_error, _text(r)
    got = _payload(r)
    assert world["credit"] in _labels(r), "labels come with the files"
    assert [f["path"] for f in got["files"]] == ["data/book.csv", "out/total.txt"]
    assert got["files"][1]["sha256"] == hashlib.sha256(b"50").hexdigest()

    seen = await env.call(sub, "python", code="import os\n(open('out/total.txt').read(), len(open('data/book.csv').read()), os.path.exists('private.txt'))")
    assert _payload(seen)["result"] == "('50', 24, False)" and world["credit"] in _labels(seen)
    sources = core.get(f"{env.core_url}/v1/tasks/{sub}/sources").json()
    assert any(s["object_ref"] == f"input:{art}" for s in sources)
    assert world["credit"] in core.get(f"{env.core_url}/v1/tasks/{sub}/label-set").json()["label_ids"]

    child, parent = await env.session(got["session_id"]), await env.session(top["session_id"])
    assert child["parent_session_id"] == top["session_id"] and child["seed_seq"] == got["seed_seq"] == parent["save_seq"]
    assert not (await env.blobs(child["session_id"]) & await env.blobs(parent["session_id"])), "copies of its own"


async def test_ending_either_session_leaves_the_others_files_alone(env):
    env.start(blob_gc_seconds=0.0)
    root = env.lead()
    first, second = env.sub(root), env.sub(root)
    top = (await env.python(root, "open('a.txt','w').write('version one')\nopen('b.txt','w').write('bee')"))["session_id"]
    subs = [(await env.ok(t, "seed_from_parent", paths=["a.txt", "b.txt"]))["session_id"] for t in (first, second)]
    before = await env.session(top)
    manifest = env.manifest(before).read_bytes()
    kept = {p: p.read_bytes() for p in await env.blobs(top)}
    mine = await env.blobs(subs[0])
    assert len(kept) == len(mine) == 2 and all(p.is_file() for p in mine)

    # A subagent changes its copy and is stopped: its files go, its lead's and its sibling's stay byte for byte.
    await env.python(first, "open('a.txt','w').write('changed by the subagent')")
    mine |= await env.blobs(subs[0])
    env.finish(first, "cancelled")
    await env.mgr.upkeep_once()
    await env.mgr.upkeep_once()
    assert (await env.session(subs[0]))["state"] == "closed"
    assert not any(p.exists() for p in mine) and not await env.blobs(subs[0])
    after = await env.session(top)
    assert after["snapshot_uri"] == before["snapshot_uri"] and env.manifest(after).read_bytes() == manifest
    assert {p: p.read_bytes() for p in await env.blobs(top)} == kept

    # The lead moves on and its old files are cleaned up; the sibling still has what it copied.
    await env.python(root, "import os\nopen('a.txt','w').write('version two')\nos.remove('b.txt')")
    summary = await env.mgr.upkeep_once()
    assert len(summary["gc_blobs"]) == 2 and not any(p.exists() for p in kept)
    assert (await env.python(second, "(open('a.txt').read(), open('b.txt').read())"))["result"] == "('version one', 'bee')"
    assert not (await env.call(root, "reset")).is_error
    await env.mgr.upkeep_once()
    assert not await env.blobs(top) and all(p.is_file() for p in await env.blobs(subs[1]))
    assert (await env.python(second, "open('a.txt').read()"))["result"] == "version one"


async def test_files_come_from_a_lead_whose_sandbox_is_paused(env):
    env.start(idle_minutes=0.001, sub_idle_minutes=60)
    root = env.lead()
    top = await env.python(root, "open('a.txt','w').write('kept')")
    await asyncio.sleep(0.15)
    assert top["session_id"] in (await env.mgr.upkeep_once())["stopped_idle"]
    sub = env.sub(root)
    await env.ok(sub, "seed_from_parent", paths=["a.txt"])
    assert (await env.python(sub, "open('a.txt').read()"))["result"] == "kept"
    assert (await env.session(top["session_id"]))["state"] == "stopped", "nobody had to start the lead's sandbox"


async def test_what_cannot_be_copied_is_refused_whole(env, core):
    env.start()
    root = env.lead()
    sub = env.sub(root)

    async def refused(task, why, paths):
        r = await env.call(task, "seed_from_parent", paths=paths)
        assert r.is_error and why in _text(r), _text(r)

    await refused(sub, "no saved files", ["a.txt"])
    await env.python(root, "open('a.txt','w').write('x')")
    await refused(root, "only a subagent", ["a.txt"])
    await refused(sub, "work folder", ["../../etc/passwd"])
    await refused(sub, "between 1 and 50", [])
    await refused(sub, "between 1 and 50", [f"{i}.txt" for i in range(51)])
    await refused(sub, "missing.txt", ["a.txt", "missing.txt"])
    got = await env.python(sub, "__import__('os').listdir('.')")
    assert "a.txt" not in got["result"], "all of them or none"

    # Somebody asked for a fresh start: the lead's old files are as good as gone.
    core.post(f"{env.core_url}/v1/spaces/{env.room}/python-session/reset", json={"actor": "ana"}).raise_for_status()
    await refused(sub, "no saved files", ["a.txt"])


async def test_nothing_is_copied_when_the_lead_holds_data_the_room_may_not_read(env, world, monkeypatch):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('a.txt','w').write('x')")
    mine = await env.python(sub, "1")
    await env.mgr.store.add_labels(top["session_id"], [world["falcon"]])  # ben, who is in the room, may not read this

    copied = []
    monkeypatch.setattr(env.snaps, "copy", lambda *a, **k: copied.append(a))
    r = await env.call(sub, "seed_from_parent", paths=["a.txt"])
    assert r.is_error and "may not read" in _text(r)
    assert not copied and not await env.blobs(mine["session_id"])
    child = await env.session(mine["session_id"])
    assert world["falcon"] not in child["label_ids"] and child["parent_session_id"] is None
    assert not await env.mgr.store.all("select 1 from sandbox_lease where session_id = %s and expires_at > now()", top["session_id"])


async def test_copying_again_replaces_what_the_subagent_made_of_it(env):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    await env.python(root, "open('a.txt','w').write('one')\nopen('b.txt','w').write('bee')")
    first = await env.ok(sub, "seed_from_parent", paths=["a.txt", "b.txt"])
    await env.python(sub, "open('a.txt','w').write('two')\nopen('mine.txt','w').write('mine')")

    # The lead's file is still what it was: the subagent asks for the original back.
    await env.ok(sub, "seed_from_parent", paths=["a.txt"])
    read = "[open(n).read() for n in ('a.txt', 'b.txt', 'mine.txt')]"
    assert (await env.python(sub, read))["result"] == "['one', 'bee', 'mine']"

    # Then the lead changes it, to something of the same length as the subagent's own next edit.
    await env.python(root, "open('a.txt','w').write('new')")
    await env.python(sub, "open('a.txt','w').write('old')")
    again = await env.ok(sub, "seed_from_parent", paths=["a.txt"])
    assert again["seed_seq"] > first["seed_seq"]
    assert (await env.python(sub, read))["result"] == "['new', 'bee', 'mine']"
    # What is saved is the new copy too, not only what is in the sandbox now.
    child = await env.session(first["session_id"])
    assert child["seed_seq"] == again["seed_seq"] and child["save_state"] == "saved"
    assert await env.mgr.store.lose_sandbox(child["session_id"], "", sandbox_id=child["sandbox_id"])
    assert (await env.python(sub, read))["result"] == "['new', 'bee', 'mine']"
    assert (await env.python(root, "open('a.txt').read()"))["result"] == "new"


async def test_the_lead_may_lose_its_sandbox_while_its_files_are_copied(env, monkeypatch):
    env.start(blob_gc_seconds=0.0)
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('a.txt','w').write('a')\nopen('b.txt','w').write('b')")
    real, held, lost = env.snaps.copy, [], False

    async def copy(*args):
        nonlocal lost
        if not lost:
            lost = True
            assert await env.mgr.store.lose_sandbox(top["session_id"], "paused", sandbox_id=top["sandbox_id"])
        held.extend(await env.mgr.store.all("select kind from sandbox_lease where session_id = %s", top["session_id"]))
        return await real(*args)

    monkeypatch.setattr(env.snaps, "copy", copy)
    await env.ok(sub, "seed_from_parent", paths=["a.txt", "b.txt"])
    assert [h["kind"] for h in held] == ["saved", "saved"], "the hold on the files stays"
    assert (await env.python(sub, "open('a.txt').read() + open('b.txt').read()"))["result"] == "ab"
    assert not await env.mgr.store.all("select 1 from sandbox_lease where session_id = %s", top["session_id"])
    assert (await env.session(top["session_id"]))["state"] == "stopped"


@pytest.mark.parametrize("how", ["lease ran out", "session closed"])
async def test_nothing_is_written_once_the_hold_on_the_leads_files_is_lost(env, monkeypatch, how):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('a.txt','w').write('a')")
    mine = await env.python(sub, "1")
    real = env.snaps.copy

    async def copy(*args):
        done = await real(*args)
        if how == "session closed":
            await env.mgr.close_session(top["session_id"], "reset")
        else:
            await env.mgr.store.one("delete from sandbox_lease where session_id = %s", top["session_id"])
        return done

    with monkeypatch.context() as m:
        m.setattr(env.snaps, "copy", copy)
        r = await env.call(sub, "seed_from_parent", paths=["a.txt"])
    assert r.is_error and ("try again" if how == "lease ran out" else "no saved files") in _text(r), _text(r)
    assert (await env.python(sub, "__import__('os').path.exists('a.txt')"))["result"] == "False"
    child = await env.session(mine["session_id"])
    assert child["parent_session_id"] is None and "a.txt" not in child["snapshot_manifest"]
    if how == "lease ran out":
        await env.ok(sub, "seed_from_parent", paths=["a.txt"])


async def test_a_hold_notices_between_renewals_that_it_is_lost(env, monkeypatch):
    env.start(lease_seconds=3.0)
    top = await env.python(env.lead(), "open('a.txt','w').write('a')")
    answers = iter([True, False])

    async def renew(*_):
        return next(answers)

    monkeypatch.setattr(env.mgr.store, "renew", renew)
    with pytest.raises(RuntimeError, match="try again"):
        async with env.mgr._hold_saved(top["session_id"], "t", "seed_from_parent", "your lead") as hold:
            assert not hold.lost
            await asyncio.sleep(2.5)
            assert hold.lost
    assert not await env.mgr.store.all("select 1 from sandbox_lease where session_id = %s", top["session_id"])


@pytest.mark.parametrize("field, value", [("bytes", "lots"), ("bytes", -5), ("sha256", "../../x"), ("sha256", 7), ("mtime_ns", [1])])
async def test_a_damaged_record_is_refused_before_anything_counts_as_read(env, world, field, value):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('a.txt','w').write('a')\nopen('b.txt','w').write('b')")
    mine = await env.python(sub, "1")
    await env.mgr.store.add_labels(top["session_id"], [world["credit"]])
    await env.mgr.store.one(
        "update sandbox_session set snapshot_manifest = jsonb_set(snapshot_manifest, %s, %s::jsonb) where session_id = %s",
        ["b.txt", field], json.dumps(value), top["session_id"],
    )  # fmt: skip
    r = await env.call(sub, "seed_from_parent", paths=["a.txt", "b.txt"])
    assert r.is_error and "saved record of b.txt is damaged" in _text(r), _text(r)
    child = await env.session(mine["session_id"])
    assert world["credit"] not in child["label_ids"] and child["parent_session_id"] is None
    assert not await env.blobs(mine["session_id"])


@pytest.mark.parametrize("how", ["gone from storage", "broken off"])
async def test_all_files_come_across_or_none(env, monkeypatch, how):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    await env.python(root, "for n in ('a', 'b', 'c', 'new/d'):\n    import os; os.makedirs('new', exist_ok=True)\n    open(n + '.txt','w').write('lead ' + n)")
    mine = await env.python(sub, "open('a.txt','w').write('my own')\nopen('c.txt','w').write('my own c')")
    before = await env.session(mine["session_id"])
    real, calls = env.mgr._place_files, []

    async def place(handle, specs, **kw):
        calls.append(specs)
        if len(calls) > 1:
            return await real(handle, specs, **kw)
        await real(handle, [s for s in specs if s["path"] != "c.txt"], **kw)
        if how == "broken off":
            raise RuntimeError("the connection broke off")
        return [s["path"] for s in specs if s["path"] != "c.txt"], ["c.txt"]

    paths = ["a.txt", "b.txt", "new/d.txt", "c.txt"]
    with monkeypatch.context() as m:
        m.setattr(env.mgr, "_place_files", place)
        r = await env.call(sub, "seed_from_parent", paths=paths)
    assert r.is_error and ("could not copy c.txt" if how == "gone from storage" else "broke off") in _text(r), _text(r)

    read = "{n: open(n).read() if __import__('os').path.exists(n) else None for n in ('a.txt', 'b.txt', 'new/d.txt', 'c.txt')}"
    left = "{'a.txt': 'my own', 'b.txt': None, 'new/d.txt': None, 'c.txt': 'my own c'}"
    assert (await env.python(sub, read))["result"] == left
    after = await env.session(mine["session_id"])
    assert after["snapshot_manifest"] == before["snapshot_manifest"] and after["parent_session_id"] is None

    await env.ok(sub, "seed_from_parent", paths=paths)
    assert "my own" not in (await env.python(sub, read))["result"]


# --- Files of a subagent that is done ---------------------------------------------------------------------------------


@pytest.mark.parametrize("ended", ["done", "failed"])
async def test_a_lead_copies_files_out_of_a_subagent_that_is_done(env, core, world, ended):
    env.start()
    epoch = core.get(f"{env.core_url}/v1/spaces/{env.room}").json()["current_epoch"]
    art = await _artifact(core, env.core_url, env.room, epoch, [world["credit"]], "book.csv", b"issuer,amt\nNorthwind,50\n")
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('deck.txt','w').write('my own')")
    await env.ok(sub, "load_data", artifact_id=art)
    theirs = await env.python(sub, "import os; os.makedirs('out')\nopen('out/deck.txt','w').write('theirs')\nopen('deck.txt','w').write('draft')")
    env.finish(sub, ended)
    assert theirs["session_id"] in (await env.mgr.upkeep_once())["stopped_idle"], "it holds no sandbox meanwhile"

    r = await env.call(root, "copy_from_subagent", subagent=sub, paths=["out/deck.txt", "deck.txt"])
    assert not r.is_error, _text(r)
    assert [f["path"] for f in _payload(r)["files"]] == ["from_subagent/out/deck.txt", "from_subagent/deck.txt"]
    assert world["credit"] in _labels(r), "labels come with the files"
    read = "[open(n).read() for n in ('deck.txt', 'from_subagent/out/deck.txt', 'from_subagent/deck.txt')]"
    assert (await env.python(root, read))["result"] == "['my own', 'theirs', 'draft']"
    sources = core.get(f"{env.core_url}/v1/tasks/{root}/sources").json()
    assert any(s["object_ref"] == f"input:{art}" for s in sources)
    lead, kept = await env.session(top["session_id"]), await env.session(theirs["session_id"])
    assert world["credit"] in lead["label_ids"] and lead["parent_session_id"] is None and kept["state"] == "stopped"
    assert not (await env.blobs(lead["session_id"]) & await env.blobs(kept["session_id"])), "copies of its own"

    [event] = [e for e in env.details(root)["sandbox_events"] if e["event_kind"] == "sandbox.collected"]
    assert (event["task_id"], event["session_id"]) == (root, top["session_id"])
    assert event["detail"]["files"] == 2 and event["detail"]["from_task_id"] == sub and "deck" not in json.dumps(event)

    # The run is over, and with it what was kept.
    mine = await env.blobs(kept["session_id"])
    env.finish(root)
    await env.mgr.upkeep_once()
    assert (await env.session(kept["session_id"]))["state"] == "closed" and not any(p.exists() for p in mine)


async def test_who_cannot_copy_from_a_subagent(env, core, stack, world):
    env.start()
    root, stranger = env.lead(), env.lead()
    one, two = env.sub(root), env.sub(root)
    got = await env.python(one, "open('a.txt','w').write('x')")

    async def refused(task, why, sub, paths=("a.txt",), **more):
        r = await env.call(task, "copy_from_subagent", subagent=sub, paths=list(paths), **more)
        assert r.is_error and why in _text(r), _text(r)

    denied = core.post(f"{stack["broker"].url}/v1/task-tokens", json={"task_id": two, "tool": "sandbox.copy_from_subagent"})
    assert denied.status_code == 403 and "delegated task" in denied.text  # a helper never gets as far as the sandbox
    await refused(stranger, "no saved files", one)  # the same person and room, but not its run
    await refused(root, "no saved files", env.sub(root))
    await refused(root, "no saved files", root)
    await refused(root, "missing.txt", one, ["a.txt", "missing.txt"])
    await refused(root, "work folder", one, into="../elsewhere")
    top = (await env.python(root, "__import__('os').path.exists('from_subagent')"))
    assert top["result"] == "False", "all of them or none"

    await env.mgr.store.add_labels(got["session_id"], [world["falcon"]])  # ben, who is in the room, may not read this
    await refused(root, "may not read", one)
    assert world["falcon"] not in (await env.session(top["session_id"]))["label_ids"]


async def test_a_subagent_put_back_to_work_has_its_files(env, core):
    env.start(max_sub_per_root=1)
    root = env.lead()
    one, two = env.sub(root), env.sub(root)
    first = await env.python(one, "df = 1\nopen('work.txt','w').write('x')")
    env.finish(one)
    await env.python(two, "1")
    env.finish(two)
    core.post(f"{env.core_url}/v1/tasks/{one}/reopen").raise_for_status()
    again = await env.python(one, SEEN)
    assert again["session_id"] == first["session_id"] and again["result"] == "(False, True)"
    assert "variables were lost" in again["notice"]


async def test_starting_fresh_in_the_chat_ends_its_subagents_sessions(env):
    env.start()
    root = env.lead()
    one, two = env.sub(root), env.sub(root)
    a, b = [await env.python(t, "df = 1\nopen('a.txt','w').write('x')") for t in (one, two)]
    env.reset()
    # One comes back by itself, the other is found by the clean-up.
    fresh = await env.python(one, SEEN.replace("work.txt", "a.txt"))
    assert fresh["result"] == "(False, False)" and fresh["session_id"] != a["session_id"]
    await env.mgr.upkeep_once()
    assert [(await env.session(r["session_id"]))["close_reason"] for r in (a, b)] == ["reset", "reset"]
    assert (await env.session(fresh["session_id"]))["state"] == "idle", "opened after the reset, so it stays"


# --- Limits -----------------------------------------------------------------------------------------------------------


async def test_a_run_has_so_many_subagents_and_an_ended_one_makes_room_at_once(env):
    env.start(max_sub_per_root=1, yield_own_minutes=0, yield_other_minutes=0)
    root = env.lead()
    one, two = env.sub(root), env.sub(root)
    top, a = await env.python(root, "df = 'lead'"), await env.python(one, "df = 'one'")
    full = await env.call(two, "python", code="1")
    assert full.is_error and "subagents" in _text(full)
    assert (await env.python(one, "df"))["result"] == "one", "a sibling is never put away to make room"

    env.finish(one)
    await env.python(two, "1")  # no clean-up round in between
    put_away = await env.session(a["session_id"])
    assert (put_away["state"], put_away["sandbox_id"]) == ("stopped", None), "its files are kept for its lead"
    assert (await env.python(root, "df"))["session_id"] == top["session_id"]


async def test_a_persons_limit_on_subagents_is_apart_from_their_conversations(env, core):
    env.start(max_per_person=1, max_sub_per_person=1, yield_own_minutes=0, yield_other_minutes=0)
    root = env.lead()
    top = await env.python(root, "df = 'lead'")
    a = await env.python(env.sub(root), "open('mine.txt','w').write('x')")
    # Another run of theirs needs the place: the idle subagent is put away with its files, the conversation is not.
    elsewhere = _new_room(core, env.core_url)
    await env.python(env.sub(env.lead(elsewhere)), "1")
    put_away = await env.session(a["session_id"])
    assert put_away["state"] == "stopped" and put_away["snapshot_uri"]
    assert (await env.python(root, "df"))["sandbox_id"] == top["sandbox_id"]


async def test_a_subagent_never_puts_away_its_lead_or_a_sibling(env, core):
    env.start(max_total=3, yield_own_minutes=0, yield_other_minutes=0)
    # The lead's session was opened by an earlier question, so it is on that question's account.
    top = await env.python(env.lead(), "df = 'lead'")
    root = env.lead()
    one, two, three = env.sub(root), env.sub(root), env.sub(root)
    a = await env.python(one, "df = 'one'")
    other = await env.python(env.lead(_new_room(core, env.core_url)), "1")

    # Of the three, only the one that has nothing to do with this run gives way, though it was used last.
    b = await env.python(two, "df = 'two'")
    assert (await env.session(other["session_id"]))["state"] == "stopped"
    full = await env.call(three, "python", code="1")
    assert full.is_error and "in use" in _text(full).lower(), _text(full)
    for got in (top, a, b):
        assert (await env.session(got["session_id"]))["sandbox_id"] == got["sandbox_id"]
    assert (await env.python(root, "df"))["result"] == "lead"


# --- Waiting for an approval ------------------------------------------------------------------------------------------


async def test_an_approved_export_goes_out_unchanged_after_the_sandbox_was_put_away(env, core):
    env.start(sub_idle_minutes=0.001, idle_minutes=60)
    core.post(f"{env.core_url}/v1/principals", json={
        "principal_id": "sub_comp", "display_name": "Comp", "barrier": "public", "is_compliance": True, "groups": ["research"],
    }).raise_for_status()  # fmt: skip
    core.post(f"{env.core_url}/v1/roles", json={"principal_id": "sub_comp", "role": "compliance_admin", "scope_id": "*"}).raise_for_status()
    policy = core.post(f"{env.core_url}/v1/approval-policies", json={
        "actor": "sub_comp", "name": "Subagent export gate", "owner_tier": "compliance", "tool_pattern": "sandbox.export",
        "stages": [{"role": "requester"}, {"role": "compliance"}], "enabled": True,
    })  # fmt: skip
    policy.raise_for_status()
    try:
        root = env.lead()
        sub = env.sub(root)
        top = await env.python(root, "df = 'lead'")
        made = await env.python(sub, "open('report.csv','w').write('issuer,amt\\nNorthwind,50\\n')")
        digest = hashlib.sha256(b"issuer,amt\nNorthwind,50\n").hexdigest()
        asked = await env.call(sub, "export", path="report.csv")
        assert asked.meta["conclave"]["status"] == "approval_required", _text(asked)
        approval = asked.meta["conclave"]["approval_id"]

        await asyncio.sleep(0.15)
        assert made["session_id"] in (await env.mgr.upkeep_once())["stopped_idle"]
        paused = await env.session(made["session_id"])
        assert paused["state"] == "stopped" and paused["sandbox_id"] is None and paused["snapshot_uri"]
        assert not (Path(env.backend.root) / made["sandbox_id"]).exists()
        assert (await env.session(top["session_id"]))["sandbox_id"] == top["sandbox_id"]

        for who in ("ana", "sub_comp"):
            r = core.post(f"{env.core_url}/v1/approvals/{approval}/decide", json={"principal_id": who, "allow": True})
            r.raise_for_status()
        assert r.json()["status"] == "approved"

        sent = await env.call(sub, "export", path="report.csv")
        assert not sent.is_error and sent.meta["conclave"]["status"] != "approval_required", _text(sent)
        got = _payload(sent)
        assert got["session_id"] == made["session_id"] and got["sandbox_id"] != made["sandbox_id"]
        stored = core.get(f"{env.core_url}/v1/artifacts/{got['artifact_id']}").json()
        assert hashlib.sha256(Path(urlparse(stored["uri"]).path).read_bytes()).hexdigest() == digest
        events = [e["event_kind"] for e in env.details(root)["sandbox_events"] if e["task_id"] == sub]
        assert events.index("sandbox.paused") < events.index("sandbox.destroyed") < len(events) - 1
        assert events[-1] == "sandbox.created", "a new sandbox for the same session"
    finally:
        core.patch(
            f"{env.core_url}/v1/approval-policies/{policy.json()['policy_id']}", json={"actor": "sub_comp", "enabled": False}
        ).raise_for_status()


# --- On the record ----------------------------------------------------------------------------------------------------


async def test_a_subagents_session_is_on_the_record_from_start_to_end(env):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('CODENAME.txt','w').write('SECRET-CONTENT')")
    got = await env.ok(sub, "seed_from_parent", paths=["CODENAME.txt"])
    env.finish(sub)
    await env.mgr.upkeep_once()
    done = [k for k, _, _ in env.events(sub)]
    assert done == ["session.opened", "sandbox.created", "sandbox.seeded", "sandbox.paused", "sandbox.destroyed"]
    env.finish(root)
    await env.mgr.upkeep_once()

    events = env.details(root)["sandbox_events"]
    mine = [e for e in events if e["task_id"] == sub]
    assert [e["event_kind"] for e in mine] == [
        "session.opened", "sandbox.created", "sandbox.seeded", "sandbox.paused", "sandbox.destroyed", "sandbox.closed",
    ]  # fmt: skip
    assert {(e["session_id"], e["session_kind"], e["root_task_id"]) for e in mine} == {(got["session_id"], "sub", root)}
    assert mine[2]["parent_session_id"] == top["session_id"] and mine[2]["detail"]["files"] == 1
    assert [e["event_kind"] for e in events if e["task_id"] == root] == ["session.opened", "sandbox.created"]
    assert "CODENAME" not in json.dumps(events) and "SECRET-CONTENT" not in json.dumps(events)

    rows = await env.mgr.store.all("select tool, root_task_id from sandbox_event where task_id = %s", sub)
    assert {r["root_task_id"] for r in rows} == {root}
    assert {"session.opened", "sandbox.seeded", "sandbox.destroyed"} <= {r["tool"] for r in rows}


async def test_work_goes_on_when_the_record_cannot_be_kept(env, monkeypatch):
    env.start()

    async def down(**_):
        raise RuntimeError("core is down")

    monkeypatch.setattr(env.mgr.core, "record_sandbox_audit", down)
    root = env.lead()
    await env.python(root, "open('a.txt','w').write('x')")
    sub = env.sub(root)
    await env.ok(sub, "seed_from_parent", paths=["a.txt"])
    assert (await env.python(sub, "open('a.txt').read()"))["result"] == "x"


async def test_what_core_missed_is_sent_later_and_kept_once(env, monkeypatch):
    env.start()
    real, mode = env.mgr.core.record_sandbox_audit, "down"

    async def record(**kw):
        if mode == "down":
            raise httpx.ConnectError("core is down")
        await real(**kw)
        if mode == "answer lost":
            raise TimeoutError

    async def waiting():
        return await env.mgr.store.unreported()

    monkeypatch.setattr(env.mgr.core, "record_sandbox_audit", record)
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('a.txt','w').write('x')")
    got = await env.ok(sub, "seed_from_parent", paths=["a.txt"])
    assert env.events(root) == env.events(sub) == []
    summary = await env.mgr.upkeep_once()
    assert summary["reported"] == 0 and any(e.startswith("audit:") for e in summary["errors"])
    assert len(await waiting()) == 5

    # Core takes them, but we don't hear that it did.
    mode = "answer lost"
    await env.mgr.upkeep_once()
    assert len(await waiting()) == 5
    mode = "up"
    assert (await env.mgr.upkeep_once())["reported"] == 5
    assert not await waiting()

    of_root = [(k, top["session_id"], b) for k, b in [("session.opened", None), ("sandbox.created", top["sandbox_id"])]]
    of_sub = [
        (k, got["session_id"], b)
        for k, b in [("session.opened", None), ("sandbox.created", got["sandbox_id"]), ("sandbox.seeded", got["sandbox_id"])]
    ]
    assert env.events(root) == of_root and env.events(sub) == of_sub
    seeded = env.details(sub)["sandbox_events"][-1]
    assert seeded["parent_session_id"] == top["session_id"] and seeded["detail"]["files"] == 1

    # Sent all over again, as after a crash between core's answer and our own note of it.
    await env.mgr.store.one("update sandbox_event set reported_at = null where report_to_core")
    assert (await env.mgr.upkeep_once())["reported"] == 5
    assert env.events(root) == of_root and env.events(sub) == of_sub
    assert (await env.mgr.upkeep_once())["reported"] == 0


async def test_one_bad_event_never_holds_up_the_others(env, monkeypatch):
    env.start()
    root = env.lead()
    top = await env.python(root, "1")
    real = env.mgr.core.record_sandbox_audit

    async def record(**kw):
        if kw["event_kind"] == "test.trips":
            request = httpx.Request("POST", "http://core")
            raise httpx.HTTPStatusError("oops", request=request, response=httpx.Response(500, request=request))
        await real(**kw)

    monkeypatch.setattr(env.mgr.core, "record_sandbox_audit", record)

    async def put(kind, task=root):
        event_id, _ = await env.mgr.store.event(
            top["sandbox_id"], top["session_id"], task, kind, {}, session_kind="conversation", report_to_core=True
        )
        return event_id

    trips = [await put("test.trips") for _ in range(4)]
    gone, good = await put("test.gone", "t_deleted"), await put("test.good")
    assert (await env.mgr.upkeep_once())["reported"] == 2
    assert [r["event_id"] for r in await env.mgr.store.unreported()] == trips
    rows = await env.mgr.store.all("select event_id, report_error from sandbox_event where event_id = any(%s)", [gone, good])
    errors = {r["event_id"]: r["report_error"] for r in rows}
    assert errors[good] is None and "404" in errors[gone], "it says that core never took it"
    assert env.events(root)[-1][0] == "test.good"


@pytest.mark.parametrize("status, body, final", [
    (404, {"detail": "unknown task"}, True), (422, {"detail": []}, True), (422, None, True),
    (404, {"detail": "Not Found"}, False),  # a core from before this route
    (400, None, False), (404, None, False),  # a proxy in between
    (400, {}, False), (404, {}, False), (404, ["unknown task"], False), (409, {"detail": "unknown task"}, False),
    (401, {}, False), (403, {}, False), (429, {}, False), (500, {}, False), (503, None, False),
])  # fmt: skip
def test_which_refusals_are_final(status, body, final):
    request = httpx.Request("POST", "http://core")
    content = {"json": body} if body is not None else {"text": "gateway"}
    exc = httpx.HTTPStatusError("no", request=request, response=httpx.Response(status, request=request, **content))
    assert sessions._refused_for_good(exc) is final
    assert not sessions._refused_for_good(TimeoutError())


@pytest.mark.parametrize("status", [400, 404])
async def test_an_event_a_proxy_turned_away_is_sent_again(env, monkeypatch, status):
    env.start()
    real, through = env.mgr.core.record_sandbox_audit, False

    async def record(**kw):
        if not through:
            request = httpx.Request("POST", "http://core")
            answer = httpx.Response(status, request=request, text="<html>no upstream</html>")
            raise httpx.HTTPStatusError("no", request=request, response=answer)
        await real(**kw)

    monkeypatch.setattr(env.mgr.core, "record_sandbox_audit", record)
    root = env.lead()
    await env.python(root, "1")
    await env.mgr.upkeep_once()
    assert [r["event_kind"] for r in await env.mgr.store.unreported()] == ["session.opened", "sandbox.created"]
    assert env.events(root) == []
    through = True
    await env.mgr.upkeep_once()
    assert await env.mgr.store.unreported() == []
    assert [e[0] for e in env.events(root)] == ["session.opened", "sandbox.created"]


async def test_an_event_sent_later_keeps_the_time_it_happened(env, monkeypatch):
    env.start()
    real, up, sent = env.mgr.core.record_sandbox_audit, True, []

    async def record(**kw):
        if not up:
            raise httpx.ConnectError("core is down")
        sent.append(kw)
        await real(**kw)

    async def happened(task):
        rows = await env.mgr.store.all("select tool, at from sandbox_event where task_id = %s and report_to_core", task)
        return {r["tool"]: r["at"] for r in rows}

    def on_record(task):
        found = env.details(task)["sandbox_events"]
        return {e["event_kind"]: datetime.fromisoformat(e["occurred_at"]) for e in found if e["task_id"] == task}

    monkeypatch.setattr(env.mgr.core, "record_sandbox_audit", record)
    root = env.lead()
    await env.python(root, "1")
    assert on_record(root) == await happened(root) != {}, "told at once, it is the same time as here"

    up = False
    sub = env.sub(root)
    await env.python(sub, "1")
    await env.mgr.store.one("update sandbox_event set at = at - interval '3 hours' where task_id = %s", sub)
    was = await happened(sub)
    up = True
    sent.clear()
    await env.mgr.upkeep_once()
    assert {kw["event_kind"]: kw["occurred_at"] for kw in sent} == was
    assert on_record(sub) == was and set(was) == {"session.opened", "sandbox.created"}
    events = env.details(root)["sandbox_events"]
    assert [e["task_id"] for e in events] == [sub, sub, root, root], "in the order it happened, not the order it was heard of"


async def test_a_follow_up_question_is_linked_to_the_session_it_uses(env, core):
    env.start()
    first, second = env.lead(), env.lead()
    top = await env.python(first, "df = 1")
    here = (top["session_id"], top["sandbox_id"])
    # Two steps at once, then one more: one record.
    await asyncio.gather(*(env.ok(second, "list_files") for _ in range(3)))
    assert (await env.python(second, "df"))["result"] == "1"
    assert env.events(second) == [("session.used", *here)]
    # The first question goes on after the second: it is on record already.
    await env.python(first, "df")
    await env.python(second, "df")
    assert env.events(second) == [("session.used", *here)]
    assert [e[0] for e in env.events(first)] == ["session.opened", "sandbox.created"]

    r = core.get(f"{env.core_url}/v1/lineage", params={"viewer": "ana", "task_id": second})
    r.raise_for_status()
    edges = [(e["from"], e["to"], e["relation"]) for e in r.json()["edges"]]
    assert (f"task:{second}", f"session:{here[0]}", "used_session") in edges
    assert (f"task:{second}", f"sandbox:{here[1]}", "ran_in") in edges


async def test_a_follow_up_is_linked_even_if_core_was_down(env, monkeypatch):
    env.start()
    top = await env.python(env.lead(), "1")

    async def down(**_):
        raise httpx.ConnectError("core is down")

    second = env.lead()
    with monkeypatch.context() as m:
        m.setattr(env.mgr.core, "record_sandbox_audit", down)
        await env.python(second, "1")
    assert env.events(second) == []
    await env.mgr.upkeep_once()
    assert env.events(second) == [("session.used", top["session_id"], top["sandbox_id"])]


async def test_what_happens_between_calls_is_on_the_account_of_the_last_question(env):
    env.start(idle_minutes=0.001)
    first, second, third = env.lead(), env.lead(), env.lead()
    top = await env.python(first, "open('a.txt','w').write('x')")
    await env.python(second, "1")
    await asyncio.sleep(0.15)
    assert top["session_id"] in (await env.mgr.upkeep_once())["stopped_idle"]
    assert [e[0] for e in env.events(second)] == ["session.used", "sandbox.paused", "sandbox.destroyed"]
    assert {e[1:] for e in env.events(second)} == {(top["session_id"], top["sandbox_id"])}

    later = await env.python(third, "open('a.txt').read()")
    assert later["session_id"] == top["session_id"] and later["sandbox_id"] != top["sandbox_id"]
    env.reset()
    await env.mgr.upkeep_once()
    assert [e[0] for e in env.events(third)] == ["sandbox.created", "session.used", "sandbox.closed", "sandbox.destroyed"]
    assert {e[2] for e in env.events(third)} == {later["sandbox_id"]}
    assert [e[0] for e in env.events(first)] == ["session.opened", "sandbox.created"], "nothing more on its account"
    assert len(env.events(second)) == 3


# --- The migration ----------------------------------------------------------------------------------------------------


def test_the_migration_says_what_existing_and_older_servers_sessions_are():
    folder = Path(store.__file__).parent / "migrations"
    files = sorted(folder.glob("*.sql"))
    new = next(f for f in files if f.name.startswith("0004"))
    name = f"conclave_sandbox_custom_migrate_{os.getpid()}"
    insert = """insert into sandbox_session (session_id, scope_key, space_id, epoch, root_task_id, started_by, background)
                values (%s, %s, 'room', 1, 't_root', 'ana', %s)"""

    def kinds(conn, prefix):
        rows = conn.execute(
            "select session_id, session_kind, owner_task_id from sandbox_session where session_id like %s", (f"{prefix}%",)
        ).fetchall()
        return {sid.removeprefix(prefix): (kind, owner) for sid, kind, owner in rows}

    expected = {"chat": ("conversation", None), "run": ("run", "t_root"), "sub": ("sub", "t_kid"), "both": ("sub", "t_kid2")}

    def add(conn, prefix):
        for sid, key, background in [
            ("chat", "chat:room:e1", False), ("run", "run:t_root", True), ("sub", "sub:t_kid", False), ("both", "sub:t_kid2", True),
        ]:  # fmt: skip
            conn.execute(insert, (prefix + sid, key, background))

    url = _fresh_db(name)
    try:
        with psycopg.connect(url, autocommit=True) as conn:
            for f in files[: files.index(new)]:
                conn.execute(f.read_text())
            add(conn, "old_")
            conn.execute(new.read_text())
            assert kinds(conn, "old_") == expected

            # The previous version goes on for a while and doesn't say the kind.
            conn.execute("update sandbox_session set state = 'closed'")
            add(conn, "legacy_")
            assert kinds(conn, "legacy_") == expected
            # Two sandboxes of one run at once, which the first migration ruled out.
            for sandbox in ("sbx_1", "sbx_2"):
                conn.execute(
                    "insert into sandbox (sandbox_id, root_task_id, space_id, epoch, template, backend) values (%s, 't_root', 'room', 1, 'python', 'local')",
                    (sandbox,),
                )
    finally:
        with psycopg.connect(url.rsplit("/", 1)[0] + "/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {name} with (force)")
