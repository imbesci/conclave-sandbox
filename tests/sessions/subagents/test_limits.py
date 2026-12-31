from __future__ import annotations

import asyncio
import hashlib
from pathlib import Path
from urllib.parse import urlparse

from tests.sessions.python.helpers import _new_room, _payload, _text


async def test_a_run_has_so_many_subagents_and_an_ended_one_makes_room_at_once(env):
    env.start(max_sub_per_root=1, yield_own_minutes=0, yield_other_minutes=0)
    root = env.lead()
    one, two = env.sub(root), env.sub(root)
    top, a = await env.python(root, "df = 'lead'"), await env.python(one, "df = 'one'")
    full = await env.call(two, "python", code="1")
    assert full.is_error and "subagents" in _text(full)
    assert (await env.python(one, "df"))["result"] == "one", "a sibling is never put away to make room"

    env.finish(one)
    await env.python(two, "1")
    put_away = await env.session(a["session_id"])
    assert (put_away["state"], put_away["sandbox_id"]) == ("stopped", None), "its files are kept for its lead"
    assert (await env.python(root, "df"))["session_id"] == top["session_id"]


async def test_a_persons_limit_on_subagents_is_apart_from_their_conversations(env, core):
    env.start(max_per_person=1, max_sub_per_person=1, yield_own_minutes=0, yield_other_minutes=0)
    root = env.lead()
    top = await env.python(root, "df = 'lead'")
    a = await env.python(env.sub(root), "open('mine.txt','w').write('x')")
    elsewhere = _new_room(core, env.core_url)
    await env.python(env.sub(env.lead(elsewhere)), "1")
    put_away = await env.session(a["session_id"])
    assert put_away["state"] == "stopped" and put_away["snapshot_uri"]
    assert (await env.python(root, "df"))["sandbox_id"] == top["sandbox_id"]


async def test_a_subagent_never_puts_away_its_lead_or_a_sibling(env, core):
    env.start(max_total=3, yield_own_minutes=0, yield_other_minutes=0)
    top = await env.python(env.lead(), "df = 'lead'")
    root = env.lead()
    one, two, three = env.sub(root), env.sub(root), env.sub(root)
    a = await env.python(one, "df = 'one'")
    other = await env.python(env.lead(_new_room(core, env.core_url)), "1")

    b = await env.python(two, "df = 'two'")
    assert (await env.session(other["session_id"]))["state"] == "stopped"
    full = await env.call(three, "python", code="1")
    assert full.is_error and "in use" in _text(full).lower(), _text(full)
    for got in (top, a, b):
        assert (await env.session(got["session_id"]))["sandbox_id"] == got["sandbox_id"]
    assert (await env.python(root, "df"))["result"] == "lead"


async def test_an_approved_export_goes_out_unchanged_after_the_sandbox_was_put_away(env, core):
    env.start(sub_idle_minutes=0.001, idle_minutes=60)
    core.post(
        f"{env.core_url}/v1/principals",
        json={
            "principal_id": "sub_comp",
            "display_name": "Comp",
            "barrier": "public",
            "is_compliance": True,
            "groups": ["research"],
        },
    ).raise_for_status()
    core.post(
        f"{env.core_url}/v1/roles",
        json={"principal_id": "sub_comp", "role": "compliance_admin", "scope_id": "*"},
    ).raise_for_status()
    policy = core.post(
        f"{env.core_url}/v1/approval-policies",
        json={
            "actor": "sub_comp",
            "name": "Subagent export gate",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.export",
            "stages": [{"role": "requester"}, {"role": "compliance"}],
            "enabled": True,
        },
    )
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
            r = core.post(
                f"{env.core_url}/v1/approvals/{approval}/decide", json={"principal_id": who, "allow": True}
            )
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
            f"{env.core_url}/v1/approval-policies/{policy.json()['policy_id']}",
            json={"actor": "sub_comp", "enabled": False},
        ).raise_for_status()
