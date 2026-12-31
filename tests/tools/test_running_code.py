from __future__ import annotations

from tests.tools.helpers import CSV, artifact, epoch_of, labels, payload, text, tool


async def test_load_compute_export_carries_labels(core, stack, world, task):
    t = task()
    art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "positions.csv", CSV.encode()
    )
    loaded = await tool(core, stack, t, "load_data", {"artifact_id": art})
    assert payload(loaded)["path"] == "data/positions.csv"
    assert world["credit"] in labels(loaded)

    code = (
        "import csv\nrows = list(csv.DictReader(open('data/positions.csv')))\n"
        "t = sum(int(r['notional']) for r in rows if r['issuer'] == 'Northwind')\nprint(t)\n"
        "open('out/total.txt','w').write(str(t)) if __import__('os').makedirs('out', exist_ok=True) is None else None\n"
    )
    ran = await tool(core, stack, t, "python", {"code": code})
    assert payload(ran)["stdout"].strip() == "15000000" and payload(ran)["exit_code"] == 0
    assert world["credit"] in labels(ran), "output carries what went in"

    exported = await tool(core, stack, t, "export", {"path": "out/total.txt"})
    art_out = core.get(f"{stack['session'].url}/v1/artifacts/{payload(exported)['artifact_id']}").json()
    assert world["credit"] in art_out["label_ids"]
    ledger = core.get(f"{stack['session'].url}/v1/tasks/{t}/label-set").json()["label_ids"]
    assert world["credit"] in ledger, "core's read log knows the task saw credit data"


async def test_python_can_import_files_saved_in_the_work_folder(core, stack, world, task):
    t = task()
    saved = await tool(
        core, stack, t, "write_file", {"path": "helpers.py", "content": "def double(x):\n    return 2 * x\n"}
    )
    assert not saved.is_error, text(saved)
    ran = await tool(core, stack, t, "python", {"code": "from helpers import double\nprint(double(21))"})
    assert payload(ran)["exit_code"] == 0, payload(ran)["stderr"]
    assert payload(ran)["stdout"].strip() == "42"


async def test_artifacts_must_belong_to_the_space_and_epoch_scope(core, stack, world, task):
    t = task()
    ep = epoch_of(core, stack, "room")
    falcon = await artifact(core, stack, "room", ep, [world["falcon"]], "falcon.csv", b"x\n")
    elsewhere = await artifact(core, stack, "personal_ana", 1, [world["credit"]], "mine.csv", b"x\n")
    a = await tool(core, stack, t, "load_data", {"artifact_id": falcon})
    b = await tool(core, stack, t, "load_data", {"artifact_id": elsewhere})
    c = await tool(core, stack, t, "load_data", {"artifact_id": "art_missing"})
    assert a.is_error and b.is_error and c.is_error
    assert text(a) == text(b) == text(c), "forbidden, foreign and missing look the same"


async def test_one_sandbox_per_conversation(core, stack, world, task):
    root = task()
    child = task(parent=root)
    followup = task()
    other_space = task(space="personal_ana", who="ana")
    await tool(core, stack, root, "write_file", {"path": "notes/plan.md", "content": "step 1"})
    hidden = await tool(core, stack, child, "read_file", {"path": "notes/plan.md"})
    assert hidden.is_error, "a subagent has a session of its own"
    seen_followup = await tool(core, stack, followup, "read_file", {"path": "notes/plan.md"})
    assert payload(seen_followup)["content"] == "step 1", "follow-up questions share the session"
    missing = await tool(core, stack, other_space, "read_file", {"path": "notes/plan.md"})
    assert missing.is_error, "another space gets its own isolated session"


async def test_no_network_and_time_limits(core, stack, world, task):
    import shutil

    t = task()
    if shutil.which("unshare") is not None:
        net = await tool(
            core,
            stack,
            t,
            "python",
            {"code": "import socket\nsocket.create_connection(('1.1.1.1', 443), timeout=3)\n"},
        )
        assert payload(net)["exit_code"] != 0
    slow = await tool(core, stack, t, "exec", {"command": "sleep 5", "timeout": 1})
    assert payload(slow)["timed_out"] is True


async def test_symlinks_and_credentials_are_blocked(core, stack, world, task):
    t = task()
    await tool(core, stack, t, "exec", {"command": "ln -s /etc/hosts escaped.txt"})
    for name in ("read_file", "export"):
        r = await tool(core, stack, t, name, {"path": "escaped.txt"})
        assert r.is_error and "work folder" in text(r), name

    fake_jwt = "eyJhbGciOiJFUzI1NiJ9.eyJzdWIiOiJ0YXNrOnQxIn0.c2lnbmF0dXJlMTIzNDU2Nzg5MA"
    await tool(core, stack, t, "write_file", {"path": "leak.txt", "content": f"token={fake_jwt}"})
    exp = await tool(core, stack, t, "export", {"path": "leak.txt"})
    assert exp.is_error and "credential" in text(exp)
    await tool(core, stack, t, "reset")


async def test_paths_stay_in_the_work_folder(core, stack, world, task):
    t = task()
    for name, args in [
        ("read_file", {"path": "../../etc/passwd"}),
        ("write_file", {"path": "/etc/x", "content": "x"}),
        ("list_files", {"path": "../"}),
        ("export", {"path": "a/../../b"}),
    ]:
        r = await tool(core, stack, t, name, args)
        assert r.is_error and "work folder" in text(r), name


async def test_background_jobs(core, stack, world, task):
    t = task()
    started = await tool(
        core, stack, t, "exec", {"command": "echo begin; sleep 1; echo end", "background": True}
    )
    job_id = payload(started)["job_id"]
    import asyncio

    for _ in range(40):
        status = payload(await tool(core, stack, t, "job_status", {"job_id": job_id}))
        if status["state"] == "done":
            break
        await asyncio.sleep(0.25)
    assert status["state"] == "done" and status["exit_code"] == 0 and "end" in status["log_tail"]
