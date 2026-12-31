from __future__ import annotations

import ast
import asyncio
import json
import os
import time
import uuid
from pathlib import Path
from urllib.parse import urlparse

import psycopg
import pytest
from sandbox_mcp.config import Limits
from sandbox_mcp.py_worker import messages

from tests.sessions.python.helpers import _artifact, _call, _labels, _new_room, _new_task, _payload, _text


async def test_interrupt_crash_recovery_and_busy_turns(core, stack, world, custom_sandbox):
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, _backend, _snaps, _db_url = custom_sandbox(limits=Limits(busy_wait=0.8, pool_size=0))
    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    await _call(core, b, served.url, t1, "python", {"code": "keep_me = 'alive'"})
    slow = _payload(
        await _call(core, b, served.url, t1, "python", {"code": "import time\ntime.sleep(10)", "timeout": 1})
    )
    assert slow["timed_out"] is True and slow["exit_code"] == 130
    after_int = _payload(await _call(core, b, served.url, t1, "python", {"code": "keep_me"}))
    assert after_int["exit_code"] == 0 and after_int["result"] == "alive"

    await _call(core, b, served.url, t1, "write_file", {"path": "persisted.txt", "content": "still here"})
    crashed = _payload(await _call(core, b, served.url, t1, "python", {"code": "import os; os._exit(42)"}))
    assert crashed["exit_code"] == -9
    assert (
        "restarted" in crashed.get("notice", "").lower()
        and "files are still there" in crashed.get("notice", "").lower()
    )
    after_crash = _payload(
        await _call(
            core,
            b,
            served.url,
            t1,
            "python",
            {"code": "('keep_me' in globals(), open('persisted.txt').read())"},
        )
    )
    assert after_crash["result"] == "(False, 'still here')"

    t2 = _new_task(core, s, room)
    c_long = asyncio.create_task(
        _call(core, b, served.url, t1, "python", {"code": "import time; time.sleep(2.2); 'first'"})
    )
    await asyncio.sleep(0.35)
    c_busy = await _call(core, b, served.url, t2, "python", {"code": "'second'"})
    assert c_busy.is_error and "busy" in _text(c_busy).lower()
    assert _payload(await c_long)["result"] == "first"

    c_short = asyncio.create_task(
        _call(core, b, served.url, t1, "python", {"code": "import time; time.sleep(0.3); x = 7; x"})
    )
    await asyncio.sleep(0.1)
    c_turn = await _call(core, b, served.url, t2, "python", {"code": "x * 3"})
    assert _payload(await c_short)["result"] == "7"
    assert not c_turn.is_error and _payload(c_turn)["result"] == "21"


async def test_idle_snapshot_restore_warm_pool_capacity_and_reset(core, stack, world, custom_sandbox):
    s, b = stack["session"].url, stack["broker"].url
    limits = Limits(
        idle_minutes=0.001,
        retention_days=7,
        max_total=2,
        max_per_person=2,
        pool_size=1,
        queue_wait=1.0,
        yield_own_minutes=60,
        yield_other_minutes=60,
    )
    served, mgr, backend, _snaps, db_url = custom_sandbox(limits=limits)

    up0 = await mgr.upkeep_once()
    assert len(up0["warmed"]) == 1
    warm_id = up0["warmed"][0]

    room = _new_room(core, s)
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]
    art = await _artifact(core, s, room, ep, [world["credit"]], "rates.csv", b"r\n0.05\n")
    t1 = _new_task(core, s, room)

    t_warm_0 = time.perf_counter()
    ld = _payload(await _call(core, b, served.url, t1, "load_data", {"artifact_id": art}))
    assert ld["sandbox_id"] == warm_id
    first_warm_ms = (time.perf_counter() - t_warm_0) * 1000
    assert first_warm_ms < 10_000

    p1 = _payload(
        await _call(
            core,
            b,
            served.url,
            t1,
            "python",
            {"code": "mem = 99\nopen('work.txt', 'w').write('saved-ok')\nmem"},
        )
    )
    assert p1["result"] == "99"
    sid = p1["session_id"]

    await asyncio.sleep(0.15)
    up1 = await mgr.upkeep_once()
    assert sid in up1["stopped_idle"]
    assert not (Path(backend.root) / warm_id).exists(), "used sandbox must be wiped from disk"

    with psycopg.connect(db_url) as conn:
        srow = conn.execute(
            "select state, sandbox_id, snapshot_uri, snapshot_sha, label_ids from sandbox_session where session_id = %s",
            (sid,),
        ).fetchone()
    assert srow[0] == "stopped" and srow[1] is None and srow[2] and srow[3]
    assert world["credit"] in srow[4]
    snap_path = Path(urlparse(srow[2]).path)
    assert snap_path.is_file()
    room_arts = core.get(f"{s}/v1/spaces/{room}/artifacts", params={"viewer": "ana"}).json()
    assert not any("snapshot" in a["name"] or a["uri"] == srow[2] for a in room_arts)

    t2 = _new_task(core, s, room)
    resumed = await _call(
        core,
        b,
        served.url,
        t2,
        "python",
        {"code": "('mem' in globals(), open('work.txt').read(), open('data/rates.csv').read().strip())"},
    )
    assert not resumed.is_error, _text(resumed)
    rp = _payload(resumed)
    assert rp["session_id"] == sid and rp["sandbox_id"] != warm_id
    assert rp["result"] == "(False, 'saved-ok', 'r\\n0.05')"
    assert (
        "files were restored" in rp.get("notice", "").lower()
        and "variables were lost" in rp.get("notice", "").lower()
    )
    assert world["credit"] in _labels(resumed), "labels must survive idle pause and restore"

    mgr.limits = limits.with_(idle_minutes=60, pool_size=0)
    await mgr.upkeep_once()
    room2 = _new_room(core, s)
    room3 = _new_room(core, s)
    r2 = await _call(core, b, served.url, _new_task(core, s, room2), "python", {"code": "2"})
    assert not r2.is_error, _text(r2)
    r3 = await _call(core, b, served.url, _new_task(core, s, room3), "python", {"code": "3"})
    assert r3.is_error and "maximum" in _text(r3).lower() or "in use" in _text(r3).lower()

    core.post(f"{s}/v1/spaces/{room}/python-session/reset", json={"actor": "ana"}).raise_for_status()
    t3 = _new_task(core, s, room)
    fresh = _payload(
        await _call(core, b, served.url, t3, "python", {"code": "__import__('os').path.exists('work.txt')"})
    )
    assert fresh["session_id"] != sid and fresh["result"] == "False"
    assert not snap_path.exists(), "reset must delete old snapshot file"

    await _call(core, b, served.url, t3, "reset")
    await _call(core, b, served.url, _new_task(core, s, room2), "reset")


async def test_database_invariants_prevent_sandbox_reuse_and_label_shrinking(core, stack, world):
    """0003 triggers & unique index enforce isolation even if application code had a bug."""
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    ep = core.get(f"{s}/v1/spaces/{room}").json()["current_epoch"]
    art = await _artifact(core, s, room, ep, [world["credit"]], "x.csv", b"a\n1\n")
    t1 = _new_task(core, s, room)
    ld = _payload(await _call(core, b, sb, t1, "load_data", {"artifact_id": art}))
    sid, sbid = ld["session_id"], ld["sandbox_id"]

    with psycopg.connect(os.environ["SANDBOX_DB_URL"]) as conn:
        with pytest.raises(psycopg.errors.RaiseException, match="never changes hands"):
            conn.execute("update sandbox set space_id = 'other_space' where sandbox_id = %s", (sbid,))
        conn.rollback()

        with pytest.raises(psycopg.errors.RaiseException, match="never handed out again"):
            conn.execute("update sandbox set status = 'ready' where sandbox_id = %s", (sbid,))
        conn.rollback()

        with pytest.raises(psycopg.errors.RaiseException, match="labels only accumulate"):
            conn.execute("update sandbox set label_ids = '{}' where sandbox_id = %s", (sbid,))
        conn.rollback()
        with pytest.raises(psycopg.errors.RaiseException, match="labels only accumulate"):
            conn.execute("update sandbox_session set label_ids = '{}' where session_id = %s", (sid,))
        conn.rollback()

        with pytest.raises(psycopg.errors.UniqueViolation):
            conn.execute(
                """insert into sandbox_session (session_id, scope_key, space_id, epoch, root_task_id, started_by, sandbox_id, state)
                   values ('ses_dup', 'chat:dup:e1', %s, %s, 't_dup', 'ana', %s, 'ready')""",
                (room, ep, sbid),
            )
        conn.rollback()


async def test_security_confinement_control_channel_and_no_secrets(core, stack, world, custom_sandbox):
    """Code in one session cannot see another session's folder, server secrets, network, or forge control replies."""
    s, b = stack["session"].url, stack["broker"].url
    served, _mgr, backend, _snaps, _db_url = custom_sandbox(limits=Limits(pool_size=0))

    r1_space, r2_space = _new_room(core, s), _new_room(core, s)
    t1, t2 = _new_task(core, s, r1_space), _new_task(core, s, r2_space)
    p1 = _payload(
        await _call(
            core, b, served.url, t1, "python", {"code": "open('secret1.txt', 'w').write('TOP_SECRET_1')\n1"}
        )
    )
    p2 = _payload(await _call(core, b, served.url, t2, "python", {"code": "2"}))

    other_file = str(Path(backend.root) / p1["sandbox_id"] / "work" / "secret1.txt")
    ctl_dir = str(Path(backend.root) / p2["sandbox_id"] / "ctl")

    env_check = _payload(
        await _call(
            core,
            b,
            served.url,
            t2,
            "python",
            {
                "code": "[k for k in __import__('os').environ if any(w in k.upper() for w in ('TOKEN', 'SECRET', 'DB_URL', 'AWS', 'KEY'))]"
            },
        )
    )
    assert env_check["result"] == "[]"

    if backend.confinement in ("seatbelt", "mounts"):
        probe = _payload(
            await _call(
                core,
                b,
                served.url,
                t2,
                "python",
                {
                    "code": (
                        f"import os, socket\n"
                        f"res = {{}}\n"
                        f"for name, path in [('other', {other_file!r}), ('ctl_pid', {ctl_dir + '/pid'!r})]:\n"
                        f"    try:\n"
                        f"        open(path).read()\n"
                        f"        res[name] = 'READ'\n"
                        f"    except OSError:\n"
                        f"        res[name] = 'BLOCKED'\n"
                        f"try:\n"
                        f"    s = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)\n"
                        f"    s.connect({ctl_dir + '/s'!r})\n"
                        f"    res['sock'] = 'CONNECTED'\n"
                        f"except OSError:\n"
                        f"    res['sock'] = 'BLOCKED'\n"
                        f"try:\n"
                        f"    socket.create_connection(('1.1.1.1', 443), timeout=2)\n"
                        f"    res['net'] = 'OPEN'\n"
                        f"except OSError:\n"
                        f"    res['net'] = 'BLOCKED'\n"
                        f"res"
                    )
                },
            )
        )
        assert (
            probe["result"]
            == "{'other': 'BLOCKED', 'ctl_pid': 'BLOCKED', 'sock': 'BLOCKED', 'net': 'BLOCKED'}"
        )

    key = bytes.fromhex("ab" * 32)
    other_key = bytes.fromhex("cd" * 32)
    sealed_req = messages.seal(key, "request", {"op": "ping", "gen": 1, "nonce": "a" * 32})
    assert messages.unseal(key, "request", sealed_req) is not None
    assert messages.unseal(key, "reply", sealed_req) is None, "direction separation must prevent reflection"
    assert messages.unseal(other_key, "request", sealed_req) is None
    assert messages.unseal(key, "reply", b'{"ok":true}\n') is None

    await _call(core, b, served.url, t1, "reset")
    await _call(core, b, served.url, t2, "reset")


async def test_pdf_and_finance_libraries_work_inside_sandbox(core, stack, world):
    """Verify pypdf, pdfplumber, reportlab, numpy_financial, scipy, statsmodels, and QuantLib inside sandbox.python."""
    s, b, sb = stack["session"].url, stack["broker"].url, stack["sandbox"].url
    room = _new_room(core, s)
    t = _new_task(core, s, room)

    code = """
import numpy as np
import numpy_financial as npf
import scipy.optimize as opt
import statsmodels.api as sm
import QuantLib as ql
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet
from pypdf import PdfReader
import pdfplumber

# 1. Build a real PDF with text and a gridded table using reportlab.
doc = SimpleDocTemplate("memo.pdf", pagesize=letter)
styles = getSampleStyleSheet()
tbl = Table([["Issuer", "Spread_bps"], ["Northwind", "245"], ["Harbor", "140"]])
tbl.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
doc.build([
    Paragraph("Northwind Credit Review 2026", styles["Title"]),
    tbl,
])

# 2. Read text with pypdf.
reader = PdfReader("memo.pdf")
pypdf_text = reader.pages[0].extract_text()

# 3. Extract table with pdfplumber.
with pdfplumber.open("memo.pdf") as pdf:
    tables = pdf.pages[0].extract_tables()

# 4. Finance calculations: numpy_financial, scipy, statsmodels, QuantLib.
irr = round(float(npf.irr([-100, 10, 10, 110])), 6)
npv = round(float(npf.npv(0.08, [-100, 40, 40, 40])), 4)
root = round(float(opt.brentq(lambda x: x**2 - 2, 1, 2)), 6)
X = sm.add_constant([1.0, 2.0, 3.0, 4.0])
slope = round(float(sm.OLS([3.0, 5.0, 7.0, 9.0], X).fit().params[1]), 6)

today = ql.Date(15, 6, 2026)
ql.Settings.instance().evaluationDate = today
schedule = ql.Schedule(today, ql.Date(15, 6, 2029), ql.Period(ql.Semiannual),
                       ql.UnitedStates(ql.UnitedStates.GovernmentBond),
                       ql.Unadjusted, ql.Unadjusted, ql.DateGeneration.Backward, False)
bond = ql.FixedRateBond(2, 100.0, schedule, [0.05], ql.ActualActual(ql.ActualActual.Bond))
clean_px = round(bond.cleanPrice(0.05, ql.ActualActual(ql.ActualActual.Bond), ql.Compounded, ql.Semiannual), 4)

{
    "pypdf_ok": "Northwind Credit Review 2026" in pypdf_text,
    "table_rows": len(tables[0]) if tables else 0,
    "irr": irr,
    "npv": npv,
    "root": root,
    "slope": slope,
    "clean_px": clean_px,
}
"""
    res = await _call(core, b, sb, t, "python", {"code": code})
    assert not res.is_error, _text(res)
    p = _payload(res)
    assert p["exit_code"] == 0, p["stderr"]
    got = ast.literal_eval(p["result"])
    assert got["pypdf_ok"] is True
    assert got["table_rows"] == 3
    assert abs(got["irr"] - 0.10) < 1e-4
    assert abs(got["npv"] - 3.0839) < 1e-3
    assert abs(got["root"] - 1.414214) < 1e-4
    assert abs(got["slope"] - 2.0) < 1e-4
    assert abs(got["clean_px"] - 100.0) < 0.05


async def test_background_runs_yield_expiry_legacy_and_supervisor_recovery(
    core, stack, world, custom_sandbox
):
    """Covers background-run isolation, idle yield, retention expiry, legacy pre-0003 row adoption, and supervisor crash recovery."""
    s, b = stack["session"].url, stack["broker"].url
    limits = Limits(
        idle_minutes=60,
        background_idle_minutes=0.001,
        retention_days=0.00001,
        max_total=1,
        max_per_person=1,
        pool_size=0,
        queue_wait=5.0,
        yield_own_minutes=0.001,
        yield_other_minutes=0.001,
    )
    served, mgr, backend, _snaps, db_url = custom_sandbox(limits=limits)
    room = _new_room(core, s)

    room_a, room_b = _new_room(core, s), _new_room(core, s)
    ta, tb = _new_task(core, s, room_a), _new_task(core, s, room_b)
    pa = _payload(
        await _call(core, b, served.url, ta, "python", {"code": "open('a.txt', 'w').write('from-a')\n1"})
    )
    await asyncio.sleep(0.12)
    pb = _payload(
        await _call(core, b, served.url, tb, "python", {"code": "open('b.txt', 'w').write('from-b')\n2"})
    )
    assert pb["result"] == "2" and pb["sandbox_id"] != pa["sandbox_id"]
    with psycopg.connect(db_url) as conn:
        st_a, snap_a = conn.execute(
            "select state, snapshot_uri from sandbox_session where session_id = %s", (pa["session_id"],)
        ).fetchone()
    assert st_a == "stopped" and snap_a
    snap_a_path = Path(urlparse(snap_a).path)
    assert snap_a_path.is_file()

    await asyncio.sleep(0.95)
    up_exp = await mgr.upkeep_once()
    assert pa["session_id"] in up_exp["expired"]
    assert not snap_a_path.exists()

    ctl_pid_file = Path(backend.root) / pb["sandbox_id"] / "ctl" / "pid"
    sup_pid = int(ctl_pid_file.read_text().strip())
    import signal

    os.kill(sup_pid, signal.SIGKILL)
    await asyncio.sleep(0.1)
    recovered = _payload(await _call(core, b, served.url, tb, "python", {"code": "open('b.txt').read()"}))
    assert recovered["exit_code"] == 0 and recovered["result"] == "from-b"
    assert "restarted" in recovered.get("notice", "").lower()
    with psycopg.connect(db_url) as conn:
        gen = conn.execute(
            "select generation from sandbox_worker where sandbox_id = %s", (pb["sandbox_id"],)
        ).fetchone()[0]
    assert gen >= 2
    await _call(core, b, served.url, tb, "reset")

    mgr.limits = limits.with_(max_total=4, max_per_person=4, retention_days=7)
    from session_svc.app import db as core_db
    from session_svc.tasks.creation.creating import create_task_in_tx
    from session_svc.tasks.creation.new_task import NewTask

    with core_db.tx() as conn:
        bg_task = create_task_in_tx(
            conn,
            NewTask(
                agent_role="analyst",
                space_id=room,
                requested_by="ana",
                purpose="monitor",
                purpose_ref="m1",
            ),
        )["task_id"]
    t_chat = _new_task(core, s, room)
    p_chat = _payload(await _call(core, b, served.url, t_chat, "python", {"code": "chat_v = 1; chat_v"}))
    p_bg = _payload(
        await _call(
            core,
            b,
            served.url,
            bg_task,
            "python",
            {"code": "open('bg.txt', 'w').write('bg'); 'chat_v' in globals()"},
        )
    )
    assert p_bg["result"] == "False" and p_bg["session_id"] != p_chat["session_id"]
    await asyncio.sleep(0.12)
    up_bg = await mgr.upkeep_once()
    assert p_bg["session_id"] in up_bg["stopped_idle"]
    with psycopg.connect(db_url) as conn:
        bg_state, bg_snap = conn.execute(
            "select state, snapshot_uri from sandbox_session where session_id = %s", (p_bg["session_id"],)
        ).fetchone()
    assert bg_state == "closed" and bg_snap is None

    room_leg = _new_room(core, s)
    ep_leg = core.get(f"{s}/v1/spaces/{room_leg}").json()["current_epoch"]
    t_leg = _new_task(core, s, room_leg)
    leg_id = f"sbx_legacy_{uuid.uuid4().hex[:8]}"
    leg_handle = await backend.create(leg_id, "python")
    await backend.put_file(leg_handle, "legacy.txt", b"pre-0003")
    with psycopg.connect(db_url, autocommit=True) as conn:
        conn.execute(
            """insert into sandbox (sandbox_id, root_task_id, space_id, epoch, template, backend, handle, label_ids, status)
               values (%s, %s, %s, %s, 'python', 'local', %s, %s, 'active')""",
            (leg_id, t_leg, room_leg, ep_leg, json.dumps(leg_handle), [world["credit"]]),
        )
    adopted = await _call(core, b, served.url, t_leg, "read_file", {"path": "legacy.txt"})
    assert not adopted.is_error, _text(adopted)
    assert _payload(adopted)["sandbox_id"] == leg_id and _payload(adopted)["content"] == "pre-0003"
    assert world["credit"] in _labels(adopted)

    await _call(core, b, served.url, t_chat, "reset")
    await _call(core, b, served.url, t_leg, "reset")
