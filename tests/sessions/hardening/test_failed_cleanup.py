from __future__ import annotations

import asyncio
import contextlib
import io
import os
import shutil
from pathlib import Path

import openpyxl
import psycopg
from sandbox_mcp.config import Limits

from tests.sessions.hardening.helpers import _artifact, _call, _new_room, _new_task, _payload, _text


async def test_local_destroy_wipes_readonly_directories(core, stack, isolated_env, tmp_path):
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, backend, _, db_url = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="ReadOnly Dir Room")
    t1 = _new_task(core, s, room)

    outside_dir = tmp_path / "outside_ro"
    outside_dir.mkdir()
    os.chmod(outside_dir, 0o500)
    try:
        r1 = _payload(
            await _call(
                core,
                b,
                sb,
                t1,
                "python",
                {
                    "code": (
                        f"import os; os.mkdir('locked'); open('locked/secret.txt', 'w').write('TOP_SECRET'); "
                        f"os.symlink({str(outside_dir)!r}, 'locked/escape_link'); os.chmod('locked', 0o500)"
                    )
                },
            )
        )
        box_id = r1["sandbox_id"]
        secret_path = Path(backend.root) / box_id / "work" / "locked" / "secret.txt"
        assert secret_path.is_file()

        res = await _call(core, b, sb, t1, "reset")
        assert not res.is_error, _text(res)

        with psycopg.connect(db_url) as conn:
            status = conn.execute("select status from sandbox where sandbox_id = %s", (box_id,)).fetchone()[0]

        assert not secret_path.exists()
        assert status == "released"
        assert (outside_dir.stat().st_mode & 0o777) == 0o500
    finally:
        os.chmod(outside_dir, 0o700)


async def test_transient_destroy_failure_stays_stopping_until_retry_succeeds(
    core, stack, isolated_env, monkeypatch
):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, db_url = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="Transient Destroy Room")
    t2 = _new_task(core, s, room)
    r2 = _payload(await _call(core, b, sb, t2, "write_file", {"path": "x.txt", "content": "1"}))
    box2 = r2["sandbox_id"]
    orig_destroy = backend.destroy

    async def boom_destroy(handle):
        raise RuntimeError("transient K8s API 503")

    monkeypatch.setattr(backend, "destroy", boom_destroy)
    with contextlib.suppress(Exception):
        await mgr.close_session(r2["session_id"], "reset")
    monkeypatch.setattr(backend, "destroy", orig_destroy)

    with psycopg.connect(db_url) as conn:
        st2 = conn.execute("select status from sandbox where sandbox_id = %s", (box2,)).fetchone()[0]
    assert st2 == "stopping", f"expected sandbox {box2} to stay 'stopping' for retry, got {st2!r}"

    await mgr.upkeep_once()
    with psycopg.connect(db_url) as conn:
        st3 = conn.execute("select status from sandbox where sandbox_id = %s", (box2,)).fetchone()[0]
    assert st3 == "released" and not (Path(backend.root) / box2).exists()


async def test_office_mutate_taints_session_before_sending_artifact_into_sandbox(
    core, stack, world, isolated_env, monkeypatch
):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, _, _ = isolated_env(limits=Limits(pool_size=0))
    sb = served.url

    room = _new_room(core, s, name="Office Taint Room")
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]

    wb = openpyxl.Workbook()
    wb.active["A1"] = "CONFIDENTIAL_CREDIT_SECRET"
    buf = io.BytesIO()
    wb.save(buf)
    art_id = await _artifact(core, s, room, ep, [world["credit"]], "secret.xlsx", buf.getvalue(), kind="xlsx")

    t1 = _new_task(core, s, room)
    p0 = _payload(await _call(core, b, sb, t1, "python", {"code": "1"}))
    sess_id = p0["session_id"]

    observed: list[tuple[bool, list[int]]] = []
    orig_run = backend.run

    async def spy_run(handle, script, timeout, stdin=None, **kw):
        if stdin and "mutate" in stdin and "data_b64" in stdin:
            row = await mgr.store.session(sess_id)
            observed.append((True, list(row["label_ids"])))
        return await orig_run(handle, script, timeout, stdin=stdin, **kw)

    monkeypatch.setattr(backend, "run", spy_run)

    res = await _call(
        core,
        b,
        sb,
        t1,
        "office_mutate",
        {"artifact_id": art_id, "operations": [{"op": "nonexistent_op"}]},
    )
    assert res.is_error
    assert observed, "expected office_mutate to execute inside the sandbox"
    _, labels_when_sent = observed[0]
    row_after = await mgr.store.session(sess_id)
    assert world["credit"] in labels_when_sent and world["credit"] in row_after["label_ids"]


async def test_concurrent_write_file_does_not_commit_open_python_file(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, backend, _, _ = isolated_env(
        limits=Limits(pool_size=0, save_interval_seconds=10.0, save_settle_seconds=0.5)
    )
    sb = served.url

    room = _new_room(core, s, name="Concurrent Save Room")
    t1 = _new_task(core, s, room)
    t2 = _new_task(core, s, room, who="ben")

    r1 = _payload(
        await _call(core, b, sb, t1, "write_file", {"path": "report.txt", "content": "complete-v1"})
    )
    box_id = r1["sandbox_id"]

    long_code = (
        "import time\n"
        "f = open('report.txt', 'w')\n"
        "f.write('HALF-WRITTEN-V2')\n"
        "f.flush()\n"
        "open('marker.ready', 'w').write('1')\n"
        "time.sleep(20)\n"
    )
    py_task = asyncio.create_task(_call(core, b, sb, t1, "python", {"code": long_code, "timeout": 25}))

    marker = Path(backend.root) / box_id / "work" / "marker.ready"
    for _ in range(50):
        if marker.exists():
            break
        await asyncio.sleep(0.1)
    assert marker.exists()

    w_res = await _call(core, b, sb, t2, "write_file", {"path": "sibling.txt", "content": "ok"})
    assert not w_res.is_error, _text(w_res)

    await backend.stop_processes(backend.handle_for(box_id))
    shutil.rmtree(Path(backend.root) / box_id, ignore_errors=True)
    with contextlib.suppress(Exception):
        await asyncio.wait_for(py_task, timeout=10)

    restored = _payload(await _call(core, b, sb, t2, "read_file", {"path": "report.txt"}))
    assert restored["content"] == "complete-v1"
    sibling = _payload(await _call(core, b, sb, t2, "read_file", {"path": "sibling.txt"}))
    assert sibling["content"] == "ok"


async def test_surplus_clean_does_not_destroy_newly_claimed_warm_sandbox(core, stack, isolated_env):
    s = stack["session"].url
    limits = Limits(pool_size=1, max_total=2)
    _served, mgr, backend, _, _ = isolated_env(limits=limits)

    up0 = await mgr.upkeep_once()
    assert len(up0["warmed"]) == 1
    warm_id = up0["warmed"][0]

    mgr.limits = limits.with_(pool_size=0)
    surplus = await mgr.store.surplus_clean(mgr.limits)
    assert [sb["sandbox_id"] for sb in surplus] == [warm_id]

    room = _new_room(core, s, name="Warm Race Room")
    t1 = _new_task(core, s, room)
    scope = await mgr.core.sandbox_scope(t1, [])
    sess = await mgr.store.open_session(scope, "python")
    act, box = await mgr.store.begin_start(sess["session_id"], mgr.holder, backend.name, mgr.limits, 5.0)
    assert act == "start" and box["sandbox_id"] == warm_id and box["status"] == "active"
    assert await mgr.store.started(sess["session_id"], mgr.holder)

    await mgr._destroy_box(warm_id, surplus[0]["handle"])
    sb_after = await mgr.store.sandbox(warm_id)
    assert sb_after["status"] == "active" and await backend.alive(surplus[0]["handle"])
