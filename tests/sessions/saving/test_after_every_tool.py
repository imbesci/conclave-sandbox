from __future__ import annotations

import asyncio
import json

import httpx
from conclave_mcp_kit import ArtifactStore

from tests.sessions.saving.helpers import (
    _call,
    _force_kill_sandbox,
    _new_room,
    _new_task,
    _payload,
    _snap_files,
    _text,
)


async def _artifact(
    core: httpx.Client, session_url: str, space: str, epoch: int, label_ids: list[int], name: str, data: bytes
) -> str:
    uri = await ArtifactStore().put(space, epoch, name, data)
    r = core.post(
        f"{session_url}/v1/artifacts",
        json={
            "space_id": space,
            "epoch": epoch,
            "label_ids": label_ids,
            "uri": uri,
            "kind": "csv",
            "name": name,
        },
    )
    r.raise_for_status()
    return r.json()["artifact_id"]


async def test_kill_right_after_every_mutating_tool_restores_exact_files(core, stack, world, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env()
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)
    art_id = await _artifact(core, s, room, 1, [world["credit"]], "prices.csv", b"ticker,px\nAAPL,200\n")

    r_py = _payload(
        await _call(
            core, b, sb, t1, "python", {"code": "x = 77\nopen('py.txt', 'w').write('from-python')\nx"}
        )
    )
    assert r_py["result"] == "77"
    await _call(core, b, sb, t1, "write_file", {"path": "sub/note.md", "content": "# Saved Immediately\n"})
    await _call(core, b, sb, t1, "exec", {"command": "printf 'from-shell' > sh.txt"})
    await _call(core, b, sb, t1, "load_data", {"artifact_id": art_id, "path": "data/prices.csv"})
    r_off = await _call(
        core,
        b,
        sb,
        t1,
        "office_create",
        {
            "format": "xlsx",
            "path": "model.xlsx",
            "title": "Quick Model",
            "export_artifact": False,
            "tables": [{"name": "Summary", "columns": ["Metric", "Value"], "rows": [["Rev", 100]]}],
        },
    )
    assert not r_off.is_error, _text(r_off)
    old_box = r_py["sandbox_id"]
    sess_id = r_py["session_id"]

    sess_row = await mgr.store.session(sess_id)
    assert sess_row["save_state"] == "saved" and sess_row["save_seq"] >= 5
    assert sess_row["snapshot_files"] == 5
    assert _snap_files(snaps)
    arts = core.get(f"{s}/v1/spaces/{room}/artifacts", params={"viewer": "ana"}).json()
    assert isinstance(arts, list)
    assert all("sandbox-snapshots" not in str(a.get("uri", "")) for a in arts)

    await _force_kill_sandbox(backend, old_box)

    r_back = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import os\n"
                    "has_x = 'x' in globals()\n"
                    "data = {\n"
                    "  'py': open('py.txt').read(),\n"
                    "  'note': open('sub/note.md').read(),\n"
                    "  'sh': open('sh.txt').read(),\n"
                    "  'csv': open('data/prices.csv').read(),\n"
                    "  'xlsx_ok': os.path.getsize('model.xlsx') > 1000,\n"
                    "  'has_x': has_x,\n"
                    "}\n"
                    "import json; json.dumps(data)"
                )
            },
        )
    )
    assert r_back["session_id"] == sess_id
    assert r_back["sandbox_id"] != old_box
    assert "restored" in r_back.get("notice", "").lower()
    assert "variables were lost" in r_back.get("notice", "").lower()
    restored = json.loads(r_back["result"])
    assert restored == {
        "py": "from-python",
        "note": "# Saved Immediately\n",
        "sh": "from-shell",
        "csv": "ticker,px\nAAPL,200\n",
        "xlsx_ok": True,
        "has_x": False,
    }


async def test_files_saved_even_on_error_timeout_interrupt_and_dead_worker(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env()
    sb = served.url

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    r_err = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "open('on_err.txt', 'w').write('err-data')\nraise ValueError('boom')"},
        )
    )
    assert r_err["exit_code"] != 0
    await _force_kill_sandbox(backend, r_err["sandbox_id"])

    r_dead = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {"code": "import os\nopen('on_dead.txt', 'w').write('dead-data')\nos._exit(42)"},
        )
    )
    assert r_dead["exit_code"] != 0
    await _force_kill_sandbox(backend, r_dead["sandbox_id"])

    r_to = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": "import time\nwith open('on_to.txt', 'w') as f:\n    f.write('to-data')\ntime.sleep(30)",
                "timeout": 2,
            },
        )
    )
    assert r_to["timed_out"] is True
    await _force_kill_sandbox(backend, r_to["sandbox_id"])

    r_init = _payload(await _call(core, b, sb, t1, "python", {"code": "1"}))
    sbx_id = r_init["sandbox_id"]
    w = await mgr.store.worker(sbx_id)

    async def _run_long():
        return await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import time\nwith open('on_int.txt', 'w') as f:\n    f.write('int-data')\ntime.sleep(30)"
                ),
                "timeout": 25,
            },
        )

    long_task = asyncio.create_task(_run_long())
    await asyncio.sleep(0.5)
    assert await mgr.worker.interrupt(backend.handle_for(sbx_id), w["control_key"], int(w["generation"]))
    r_int = _payload(await long_task)
    assert r_int["exit_code"] != 0
    await _force_kill_sandbox(backend, sbx_id)

    check = _payload(
        await _call(
            core,
            b,
            sb,
            t1,
            "python",
            {
                "code": (
                    "import json; json.dumps({"
                    "'err': open('on_err.txt').read(), "
                    "'dead': open('on_dead.txt').read(), "
                    "'to': open('on_to.txt').read(), "
                    "'int': open('on_int.txt').read()})"
                )
            },
        )
    )
    assert json.loads(check["result"]) == {
        "err": "err-data",
        "dead": "dead-data",
        "to": "to-data",
        "int": "int-data",
    }
