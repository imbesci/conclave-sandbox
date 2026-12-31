from __future__ import annotations

import json
from datetime import datetime

import httpx
import pytest
from sandbox_mcp.sessions import errors as sessions_errors


async def test_a_subagents_session_is_on_the_record_from_start_to_end(env):
    env.start()
    root = env.lead()
    sub = env.sub(root)
    top = await env.python(root, "open('CODENAME.txt','w').write('SECRET-CONTENT')")
    got = await env.ok(sub, "seed_from_parent", paths=["CODENAME.txt"])
    env.finish(sub)
    await env.mgr.upkeep_once()
    done = [k for k, _, _ in env.events(sub)]
    assert done == [
        "session.opened",
        "sandbox.created",
        "sandbox.seeded",
        "sandbox.paused",
        "sandbox.destroyed",
    ]
    env.finish(root)
    await env.mgr.upkeep_once()

    events = env.details(root)["sandbox_events"]
    mine = [e for e in events if e["task_id"] == sub]
    assert [e["event_kind"] for e in mine] == [
        "session.opened",
        "sandbox.created",
        "sandbox.seeded",
        "sandbox.paused",
        "sandbox.destroyed",
        "sandbox.closed",
    ]
    assert {(e["session_id"], e["session_kind"], e["root_task_id"]) for e in mine} == {
        (got["session_id"], "sub", root)
    }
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

    mode = "answer lost"
    await env.mgr.upkeep_once()
    assert len(await waiting()) == 5
    mode = "up"
    assert (await env.mgr.upkeep_once())["reported"] == 5
    assert not await waiting()

    of_root = [
        (k, top["session_id"], b)
        for k, b in [("session.opened", None), ("sandbox.created", top["sandbox_id"])]
    ]
    of_sub = [
        (k, got["session_id"], b)
        for k, b in [
            ("session.opened", None),
            ("sandbox.created", got["sandbox_id"]),
            ("sandbox.seeded", got["sandbox_id"]),
        ]
    ]
    assert env.events(root) == of_root and env.events(sub) == of_sub
    seeded = env.details(sub)["sandbox_events"][-1]
    assert seeded["parent_session_id"] == top["session_id"] and seeded["detail"]["files"] == 1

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
            raise httpx.HTTPStatusError(
                "oops", request=request, response=httpx.Response(500, request=request)
            )
        await real(**kw)

    monkeypatch.setattr(env.mgr.core, "record_sandbox_audit", record)

    async def put(kind, task=root):
        event_id, _ = await env.mgr.store.event(
            top["sandbox_id"],
            top["session_id"],
            task,
            kind,
            {},
            session_kind="conversation",
            report_to_core=True,
        )
        return event_id

    trips = [await put("test.trips") for _ in range(4)]
    gone, good = await put("test.gone", "t_deleted"), await put("test.good")
    assert (await env.mgr.upkeep_once())["reported"] == 2
    assert [r["event_id"] for r in await env.mgr.store.unreported()] == trips
    rows = await env.mgr.store.all(
        "select event_id, report_error from sandbox_event where event_id = any(%s)", [gone, good]
    )
    errors = {r["event_id"]: r["report_error"] for r in rows}
    assert errors[good] is None and "404" in errors[gone], "it says that core never took it"
    assert env.events(root)[-1][0] == "test.good"


@pytest.mark.parametrize(
    "status, body, final",
    [
        (404, {"detail": "unknown task"}, True),
        (422, {"detail": []}, True),
        (422, None, True),
        (404, {"detail": "Not Found"}, False),
        (400, None, False),
        (404, None, False),
        (400, {}, False),
        (404, {}, False),
        (404, ["unknown task"], False),
        (409, {"detail": "unknown task"}, False),
        (401, {}, False),
        (403, {}, False),
        (429, {}, False),
        (500, {}, False),
        (503, None, False),
    ],
)
def test_which_refusals_are_final(status, body, final):
    request = httpx.Request("POST", "http://core")
    content = {"json": body} if body is not None else {"text": "gateway"}
    exc = httpx.HTTPStatusError(
        "no", request=request, response=httpx.Response(status, request=request, **content)
    )
    assert sessions_errors._refused_for_good(exc) is final
    assert not sessions_errors._refused_for_good(TimeoutError())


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
    assert [r["event_kind"] for r in await env.mgr.store.unreported()] == [
        "session.opened",
        "sandbox.created",
    ]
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
        rows = await env.mgr.store.all(
            "select tool, at from sandbox_event where task_id = %s and report_to_core", task
        )
        return {r["tool"]: r["at"] for r in rows}

    def on_record(task):
        found = env.details(task)["sandbox_events"]
        return {
            e["event_kind"]: datetime.fromisoformat(e["occurred_at"]) for e in found if e["task_id"] == task
        }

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
    assert [e["task_id"] for e in events] == [sub, sub, root, root], (
        "in the order it happened, not the order it was heard of"
    )
