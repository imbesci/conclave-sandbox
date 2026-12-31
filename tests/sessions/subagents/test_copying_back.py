from __future__ import annotations

import json

import pytest

from tests.sessions.python.helpers import _artifact, _labels, _payload, _text
from tests.sessions.subagents.helpers import SEEN


@pytest.mark.parametrize("ended", ["done", "failed"])
async def test_a_lead_copies_files_out_of_a_subagent_that_is_done(env, core, world, ended):
    env.start()
    epoch = core.get(f"{env.core_url}/v1/spaces/{env.room}").json()["current_epoch"]
    art = await _artifact(
        core, env.core_url, env.room, epoch, [world["credit"]], "book.csv", b"issuer,amt\nNorthwind,50\n"
    )
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('deck.txt','w').write('my own')")
    await env.ok(sub, "load_data", artifact_id=art)
    theirs = await env.python(
        sub,
        "import os; os.makedirs('out')\nopen('out/deck.txt','w').write('theirs')\nopen('deck.txt','w').write('draft')",
    )
    env.finish(sub, ended)
    assert theirs["session_id"] in (await env.mgr.upkeep_once())["stopped_idle"], (
        "it holds no sandbox meanwhile"
    )

    r = await env.call(root, "copy_from_subagent", subagent=sub, paths=["out/deck.txt", "deck.txt"])
    assert not r.is_error, _text(r)
    assert [f["path"] for f in _payload(r)["files"]] == [
        "from_subagent/out/deck.txt",
        "from_subagent/deck.txt",
    ]
    assert world["credit"] in _labels(r), "labels come with the files"
    read = "[open(n).read() for n in ('deck.txt', 'from_subagent/out/deck.txt', 'from_subagent/deck.txt')]"
    assert (await env.python(root, read))["result"] == "['my own', 'theirs', 'draft']"
    sources = core.get(f"{env.core_url}/v1/tasks/{root}/sources").json()
    assert any(s["object_ref"] == f"input:{art}" for s in sources)
    lead, kept = await env.session(top["session_id"]), await env.session(theirs["session_id"])
    assert (
        world["credit"] in lead["label_ids"]
        and lead["parent_session_id"] is None
        and kept["state"] == "stopped"
    )
    assert not (await env.blobs(lead["session_id"]) & await env.blobs(kept["session_id"])), (
        "copies of its own"
    )

    [event] = [e for e in env.details(root)["sandbox_events"] if e["event_kind"] == "sandbox.collected"]
    assert (event["task_id"], event["session_id"]) == (root, top["session_id"])
    assert (
        event["detail"]["files"] == 2
        and event["detail"]["from_task_id"] == sub
        and "deck" not in json.dumps(event)
    )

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

    denied = core.post(
        f"{stack['broker'].url}/v1/task-tokens", json={"task_id": two, "tool": "sandbox.copy_from_subagent"}
    )
    assert denied.status_code == 403 and "delegated task" in denied.text
    await refused(stranger, "no saved files", one)
    await refused(root, "no saved files", env.sub(root))
    await refused(root, "no saved files", root)
    await refused(root, "missing.txt", one, ["a.txt", "missing.txt"])
    await refused(root, "work folder", one, into="../elsewhere")
    top = await env.python(root, "__import__('os').path.exists('from_subagent')")
    assert top["result"] == "False", "all of them or none"

    await env.mgr.store.add_labels(got["session_id"], [world["falcon"]])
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
    fresh = await env.python(one, SEEN.replace("work.txt", "a.txt"))
    assert fresh["result"] == "(False, False)" and fresh["session_id"] != a["session_id"]
    await env.mgr.upkeep_once()
    assert [(await env.session(r["session_id"]))["close_reason"] for r in (a, b)] == ["reset", "reset"]
    assert (await env.session(fresh["session_id"]))["state"] == "idle", "opened after the reset, so it stays"
