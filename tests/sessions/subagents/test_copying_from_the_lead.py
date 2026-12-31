from __future__ import annotations

import asyncio
import hashlib
import json
from types import SimpleNamespace

import pytest

from tests.sessions.python.helpers import _artifact, _labels, _payload, _text
from tests.sessions.subagents.helpers import SEEN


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
    assert (await env.python(one, "df"))["result"] == "one"


async def test_a_subagent_cannot_reset_or_release(env):
    env.start()
    sub = env.sub(env.lead())
    got = await env.python(sub, "df = 1")
    call = SimpleNamespace(claims=SimpleNamespace(task_id=sub), scope=None)
    for reason in ("reset", "release"):
        with pytest.raises(PermissionError, match="ends with its task"):
            await env.mgr.reset(call, reason)
    assert (await env.python(sub, "df"))["session_id"] == got["session_id"]


async def test_named_files_come_across_with_their_labels_and_sources(env, core, world):
    env.start()
    epoch = core.get(f"{env.core_url}/v1/spaces/{env.room}").json()["current_epoch"]
    art = await _artifact(
        core, env.core_url, env.room, epoch, [world["credit"]], "book.csv", b"issuer,amt\nNorthwind,50\n"
    )
    earlier = env.lead()
    sub = env.sub(env.lead())
    await env.ok(earlier, "load_data", artifact_id=art)
    top = await env.python(
        earlier,
        "import os; os.makedirs('out')\nopen('out/total.txt','w').write('50')\nopen('private.txt','w').write('no')",
    )

    clean = await env.call(sub, "python", code=SEEN)
    assert world["credit"] not in _labels(clean)
    r = await env.call(sub, "seed_from_parent", paths=["data/book.csv", "out/total.txt", "out/total.txt"])
    assert not r.is_error, _text(r)
    got = _payload(r)
    assert world["credit"] in _labels(r), "labels come with the files"
    assert [f["path"] for f in got["files"]] == ["data/book.csv", "out/total.txt"]
    assert got["files"][1]["sha256"] == hashlib.sha256(b"50").hexdigest()

    seen = await env.call(
        sub,
        "python",
        code="import os\n(open('out/total.txt').read(), len(open('data/book.csv').read()), os.path.exists('private.txt'))",
    )
    assert _payload(seen)["result"] == "('50', 24, False)" and world["credit"] in _labels(seen)
    sources = core.get(f"{env.core_url}/v1/tasks/{sub}/sources").json()
    assert any(s["object_ref"] == f"input:{art}" for s in sources)
    assert world["credit"] in core.get(f"{env.core_url}/v1/tasks/{sub}/label-set").json()["label_ids"]

    child, parent = await env.session(got["session_id"]), await env.session(top["session_id"])
    assert (
        child["parent_session_id"] == top["session_id"]
        and child["seed_seq"] == got["seed_seq"] == parent["save_seq"]
    )
    assert not (await env.blobs(child["session_id"]) & await env.blobs(parent["session_id"])), (
        "copies of its own"
    )


async def test_ending_either_session_leaves_the_others_files_alone(env):
    env.start(blob_gc_seconds=0.0)
    root = env.lead()
    first, second = env.sub(root), env.sub(root)
    top = (await env.python(root, "open('a.txt','w').write('version one')\nopen('b.txt','w').write('bee')"))[
        "session_id"
    ]
    subs = [
        (await env.ok(t, "seed_from_parent", paths=["a.txt", "b.txt"]))["session_id"] for t in (first, second)
    ]
    before = await env.session(top)
    manifest = env.manifest(before).read_bytes()
    kept = {p: p.read_bytes() for p in await env.blobs(top)}
    mine = await env.blobs(subs[0])
    assert len(kept) == len(mine) == 2 and all(p.is_file() for p in mine)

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

    await env.python(root, "import os\nopen('a.txt','w').write('version two')\nos.remove('b.txt')")
    summary = await env.mgr.upkeep_once()
    assert len(summary["gc_blobs"]) == 2 and not any(p.exists() for p in kept)
    assert (await env.python(second, "(open('a.txt').read(), open('b.txt').read())"))[
        "result"
    ] == "('version one', 'bee')"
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
    assert (await env.session(top["session_id"]))["state"] == "stopped", (
        "nobody had to start the lead's sandbox"
    )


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

    core.post(
        f"{env.core_url}/v1/spaces/{env.room}/python-session/reset", json={"actor": "ana"}
    ).raise_for_status()
    await refused(sub, "no saved files", ["a.txt"])


async def test_nothing_is_copied_when_the_lead_holds_data_the_room_may_not_read(env, world, monkeypatch):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('a.txt','w').write('x')")
    mine = await env.python(sub, "1")
    await env.mgr.store.add_labels(top["session_id"], [world["falcon"]])

    copied = []
    monkeypatch.setattr(env.snaps, "copy", lambda *a, **k: copied.append(a))
    r = await env.call(sub, "seed_from_parent", paths=["a.txt"])
    assert r.is_error and "may not read" in _text(r)
    assert not copied and not await env.blobs(mine["session_id"])
    child = await env.session(mine["session_id"])
    assert world["falcon"] not in child["label_ids"] and child["parent_session_id"] is None
    assert not await env.mgr.store.all(
        "select 1 from sandbox_lease where session_id = %s and expires_at > now()", top["session_id"]
    )


async def test_copying_again_replaces_what_the_subagent_made_of_it(env):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    await env.python(root, "open('a.txt','w').write('one')\nopen('b.txt','w').write('bee')")
    first = await env.ok(sub, "seed_from_parent", paths=["a.txt", "b.txt"])
    await env.python(sub, "open('a.txt','w').write('two')\nopen('mine.txt','w').write('mine')")

    await env.ok(sub, "seed_from_parent", paths=["a.txt"])
    read = "[open(n).read() for n in ('a.txt', 'b.txt', 'mine.txt')]"
    assert (await env.python(sub, read))["result"] == "['one', 'bee', 'mine']"

    await env.python(root, "open('a.txt','w').write('new')")
    await env.python(sub, "open('a.txt','w').write('old')")
    again = await env.ok(sub, "seed_from_parent", paths=["a.txt"])
    assert again["seed_seq"] > first["seed_seq"]
    assert (await env.python(sub, read))["result"] == "['new', 'bee', 'mine']"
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
        held.extend(
            await env.mgr.store.all("select kind from sandbox_lease where session_id = %s", top["session_id"])
        )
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


@pytest.mark.parametrize(
    "field, value",
    [("bytes", "lots"), ("bytes", -5), ("sha256", "../../x"), ("sha256", 7), ("mtime_ns", [1])],
)
async def test_a_damaged_record_is_refused_before_anything_counts_as_read(env, world, field, value):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('a.txt','w').write('a')\nopen('b.txt','w').write('b')")
    mine = await env.python(sub, "1")
    await env.mgr.store.add_labels(top["session_id"], [world["credit"]])
    await env.mgr.store.one(
        "update sandbox_session set snapshot_manifest = jsonb_set(snapshot_manifest, %s, %s::jsonb) where session_id = %s",
        ["b.txt", field],
        json.dumps(value),
        top["session_id"],
    )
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
    await env.python(
        root,
        "for n in ('a', 'b', 'c', 'new/d'):\n    import os; os.makedirs('new', exist_ok=True)\n    open(n + '.txt','w').write('lead ' + n)",
    )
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
    assert r.is_error and ("could not copy c.txt" if how == "gone from storage" else "broke off") in _text(
        r
    ), _text(r)

    read = "{n: open(n).read() if __import__('os').path.exists(n) else None for n in ('a.txt', 'b.txt', 'new/d.txt', 'c.txt')}"
    left = "{'a.txt': 'my own', 'b.txt': None, 'new/d.txt': None, 'c.txt': 'my own c'}"
    assert (await env.python(sub, read))["result"] == left
    after = await env.session(mine["session_id"])
    assert after["snapshot_manifest"] == before["snapshot_manifest"] and after["parent_session_id"] is None

    await env.ok(sub, "seed_from_parent", paths=paths)
    assert "my own" not in (await env.python(sub, read))["result"]
