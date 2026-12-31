from __future__ import annotations

import httpx
from mcp import Client
from mcp.client.streamable_http import streamable_http_client

from tests.sessions.python.helpers import _artifact, _call, _labels, _new_room, _new_task, _payload, _text


def _post_msg(core: httpx.Client, session_url: str, space: str, who: str = "ana") -> str:
    r = core.post(
        f"{session_url}/v1/spaces/{space}/messages", json={"author": who, "body": {"text": "thread root"}}
    )
    r.raise_for_status()
    return r.json()["message_id"]


async def test_python_persists_across_steps_and_followup_questions(core, stack, world):
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    r1 = await _call(
        core,
        b,
        sb,
        t1,
        "python",
        {"code": "import pandas as pd\ndf = pd.DataFrame({'a': [10, 20, 30]})\nval = 42\nval"},
    )
    assert not r1.is_error, _text(r1)
    p1 = _payload(r1)
    assert p1["exit_code"] == 0 and p1["result"] == "42"
    assert any(v.startswith("df (DataFrame 3x1)") for v in p1["variables"])
    assert any(v.startswith("val (int)") for v in p1["variables"])

    r2 = await _call(core, b, sb, t1, "python", {"code": "int(df['a'].sum()) + val"})
    p2 = _payload(r2)
    assert p2["exit_code"] == 0 and p2["result"] == "102"
    assert p2["session_id"] == p1["session_id"] and p2["sandbox_id"] == p1["sandbox_id"]

    t2 = _new_task(core, s, room, who="ben")
    r3 = await _call(core, b, sb, t2, "python", {"code": "df['b'] = df['a'] * 2\nint(df['b'].sum())"})
    p3 = _payload(r3)
    assert p3["exit_code"] == 0 and p3["result"] == "120"
    assert p3["session_id"] == p1["session_id"] and p3["sandbox_id"] == p1["sandbox_id"]

    await _call(core, b, sb, t2, "write_file", {"path": "calc.py", "content": "FACTOR = 3\n"})
    m1 = _payload(await _call(core, b, sb, t2, "python", {"code": "import calc\ncalc.FACTOR"}))
    assert m1["result"] == "3"
    await _call(core, b, sb, t2, "write_file", {"path": "calc.py", "content": "FACTOR = 9\n"})
    m2 = _payload(await _call(core, b, sb, t2, "python", {"code": "import calc\ncalc.FACTOR"}))
    assert m2["result"] == "9"

    mk = await _call(
        core,
        b,
        sb,
        t2,
        "office_create",
        {
            "format": "xlsx",
            "path": "shared_book.xlsx",
            "title": "Shared",
            "tables": [{"name": "T", "columns": ["K", "V"], "rows": [["sum", 120.0]]}],
            "export_artifact": False,
        },
    )
    assert not mk.is_error, _text(mk)
    seen_by_py = _payload(
        await _call(
            core,
            b,
            sb,
            t2,
            "python",
            {"code": "import openpyxl; wb = openpyxl.load_workbook('shared_book.xlsx'); wb.sheetnames"},
        )
    )
    assert seen_by_py["exit_code"] == 0 and "Financial Model" in seen_by_py["result"]


async def test_threads_and_epochs_do_not_mix_data(core, stack, world):
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    root1 = _post_msg(core, s, room)
    root2 = _post_msg(core, s, room)

    t_main = _new_task(core, s, room)
    t_th1 = _new_task(core, s, room, thread_root_id=root1)
    t_th2 = _new_task(core, s, room, thread_root_id=root2)

    await _call(
        core, b, sb, t_main, "python", {"code": "secret = 'main'\nopen('where.txt', 'w').write('main')"}
    )
    await _call(core, b, sb, t_th1, "python", {"code": "secret = 't1'\nopen('where.txt', 'w').write('t1')"})

    check_t2 = _payload(
        await _call(
            core,
            b,
            sb,
            t_th2,
            "python",
            {"code": "('secret' in globals(), __import__('os').path.exists('where.txt'))"},
        )
    )
    assert check_t2["result"] == "(False, False)"

    assert (
        _payload(await _call(core, b, sb, t_th1, "python", {"code": "(secret, open('where.txt').read())"}))[
            "result"
        ]
        == "('t1', 't1')"
    )
    assert (
        _payload(await _call(core, b, sb, t_main, "python", {"code": "(secret, open('where.txt').read())"}))[
            "result"
        ]
        == "('main', 'main')"
    )

    core.post(
        f"{s}/v1/principals",
        json={
            "principal_id": "carl",
            "display_name": "Carl",
            "barrier": "public",
            "groups": ["research", "credit"],
        },
    ).raise_for_status()
    core.post(
        f"{s}/v1/spaces/{room}/members", json={"principal_id": "carl", "added_by": "ana"}
    ).raise_for_status()

    t_ep2 = _new_task(core, s, room)
    ep2_check = _payload(
        await _call(
            core,
            b,
            sb,
            t_ep2,
            "python",
            {"code": "('secret' in globals(), __import__('os').path.exists('where.txt'))"},
        )
    )
    assert ep2_check["result"] == "(False, False)"
    assert ep2_check["session_id"] != _payload(await _call(core, b, sb, t_main, "list_files"))["session_id"]


async def test_labels_and_inputs_accumulate_across_questions_and_citations_open(core, stack, world):
    """Question 1 loads credit-labeled data; Question 2 exports derived output without calling load_data.
    Question 2's outputs, exported artifact, core read_log, and sandbox_cell citation MUST carry credit."""
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]
    art_id = await _artifact(core, s, room, ep, [world["credit"]], "book.csv", b"issuer,amt\nNorthwind,50\n")

    q1 = _new_task(core, s, room, who="ana")
    ld = await _call(core, b, sb, q1, "load_data", {"artifact_id": art_id})
    assert not ld.is_error and world["credit"] in _labels(ld)
    c1 = await _call(
        core,
        b,
        sb,
        q1,
        "python",
        {"code": "import pandas as pd\nbook = pd.read_csv('data/book.csv')\nint(book['amt'].sum())"},
    )
    assert _payload(c1)["result"] == "50"

    q2 = _new_task(core, s, room, who="ben")
    c2 = await _call(
        core,
        b,
        sb,
        q2,
        "python",
        {"code": "total = int(book['amt'].sum()) * 2\nopen('out.txt', 'w').write(str(total))\ntotal"},
    )
    assert not c2.is_error, _text(c2)
    p2 = _payload(c2)
    assert p2["result"] == "100"
    assert world["credit"] in _labels(c2), "Q2 output must carry Q1's credit label"

    exp = await _call(core, b, sb, q2, "export", {"path": "out.txt"})
    assert not exp.is_error, _text(exp)
    assert world["credit"] in _labels(exp)
    exp_art = core.get(f"{s}/v1/artifacts/{_payload(exp)['artifact_id']}").json()
    assert world["credit"] in exp_art["label_ids"], "Q2 exported artifact must carry Q1's credit label"

    q2_labels = core.get(f"{s}/v1/tasks/{q2}/label-set").json()["label_ids"]
    assert world["credit"] in q2_labels
    q2_sources = core.get(f"{s}/v1/tasks/{q2}/sources").json()
    assert any(src["object_ref"] == f"input:{art_id}" for src in q2_sources)

    cite = core.get(
        f"{s}/v1/citations",
        params={"server": "sandbox", "object_ref": p2["cell_ref"], "viewer": "ben", "task_id": q2},
    )
    assert cite.status_code == 200, cite.text
    cj = cite.json()
    assert cj["kind"] == "sandbox_cell"
    assert "data/book.csv" in cj["evidence"]["inputs"]
    assert "100" in cj["evidence"]["stdout"]

    r_tok = core.post(f"{b}/v1/task-tokens", json={"task_id": q2, "tool": "sandbox.python"})
    assert r_tok.status_code == 200
    q2_token = r_tok.json()["token"]
    core.post(
        f"{s}/v1/entitlements/events", json={"principal_id": "ben", "group_id": "credit", "op": "remove"}
    ).raise_for_status()
    try:
        denied_cite = core.get(
            f"{s}/v1/citations",
            params={"server": "sandbox", "object_ref": p2["cell_ref"], "viewer": "ben", "task_id": q2},
        )
        assert denied_cite.status_code == 404
        async with (
            httpx.AsyncClient(headers={"Authorization": f"Bearer {q2_token}"}, timeout=60) as http,
            Client(streamable_http_client(f"{sb}/mcp", http_client=http)) as client,
        ):
            denied_call = await client.call_tool("python", {"code": "1+1"})
        assert denied_call.is_error and "access changed" in _text(denied_call)

        q3 = _new_task(core, s, room, who="ben")
        clean_ep2 = _payload(
            await _call(
                core,
                b,
                sb,
                q3,
                "python",
                {"code": "('book' in globals(), __import__('os').path.exists('data/book.csv'))"},
            )
        )
        assert clean_ep2["result"] == "(False, False)" and clean_ep2["session_id"] != p2["session_id"]
    finally:
        core.post(
            f"{s}/v1/entitlements/events", json={"principal_id": "ben", "group_id": "credit", "op": "add"}
        ).raise_for_status()
