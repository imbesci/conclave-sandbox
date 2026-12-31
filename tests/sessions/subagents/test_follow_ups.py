from __future__ import annotations

import asyncio
import os
from pathlib import Path

import httpx
import psycopg
import sandbox_mcp

from tests.conftest import _fresh_db


async def test_a_follow_up_question_is_linked_to_the_session_it_uses(env, core):
    env.start()
    first, second = env.lead(), env.lead()
    top = await env.python(first, "df = 1")
    here = (top["session_id"], top["sandbox_id"])
    await asyncio.gather(*(env.ok(second, "list_files") for _ in range(3)))
    assert (await env.python(second, "df"))["result"] == "1"
    assert env.events(second) == [("session.used", *here)]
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
    assert [e[0] for e in env.events(third)] == [
        "sandbox.created",
        "session.used",
        "sandbox.closed",
        "sandbox.destroyed",
    ]
    assert {e[2] for e in env.events(third)} == {later["sandbox_id"]}
    assert [e[0] for e in env.events(first)] == ["session.opened", "sandbox.created"], (
        "nothing more on its account"
    )
    assert len(env.events(second)) == 3


def test_the_migration_says_what_existing_and_older_servers_sessions_are():
    folder = Path(sandbox_mcp.__file__).parent / "migrations"
    files = sorted(folder.glob("*.sql"))
    new = next(f for f in files if f.name.startswith("0004"))
    name = f"conclave_sandbox_custom_migrate_{os.getpid()}"
    insert = """insert into sandbox_session (session_id, scope_key, space_id, epoch, root_task_id, started_by, background)
                values (%s, %s, 'room', 1, 't_root', 'ana', %s)"""

    def kinds(conn, prefix):
        rows = conn.execute(
            "select session_id, session_kind, owner_task_id from sandbox_session where session_id like %s",
            (f"{prefix}%",),
        ).fetchall()
        return {sid.removeprefix(prefix): (kind, owner) for sid, kind, owner in rows}

    expected = {
        "chat": ("conversation", None),
        "run": ("run", "t_root"),
        "sub": ("sub", "t_kid"),
        "both": ("sub", "t_kid2"),
    }

    def add(conn, prefix):
        for sid, key, background in [
            ("chat", "chat:room:e1", False),
            ("run", "run:t_root", True),
            ("sub", "sub:t_kid", False),
            ("both", "sub:t_kid2", True),
        ]:
            conn.execute(insert, (prefix + sid, key, background))

    url = _fresh_db(name)
    try:
        with psycopg.connect(url, autocommit=True) as conn:
            for f in files[: files.index(new)]:
                conn.execute(f.read_text())
            add(conn, "old_")
            conn.execute(new.read_text())
            assert kinds(conn, "old_") == expected

            conn.execute("update sandbox_session set state = 'closed'")
            add(conn, "legacy_")
            assert kinds(conn, "legacy_") == expected
            for sandbox in ("sbx_1", "sbx_2"):
                conn.execute(
                    "insert into sandbox (sandbox_id, root_task_id, space_id, epoch, template, backend) values (%s, 't_root', 'room', 1, 'python', 'local')",
                    (sandbox,),
                )
    finally:
        with psycopg.connect(url.rsplit("/", 1)[0] + "/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {name} with (force)")
