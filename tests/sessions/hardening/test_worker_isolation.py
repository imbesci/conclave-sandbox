from __future__ import annotations

import asyncio
import contextlib
import secrets
import sys
import uuid
from pathlib import Path

from sandbox_mcp.backends.local.backend import LocalBackend
from sandbox_mcp.worker import Worker


async def test_py_worker_blocks_forgery_and_stops_all_stray_activity_after_step(tmp_path):
    b = LocalBackend(str(tmp_path))
    h = await b.create("sbx_f13", "python")
    w = Worker(b)
    key = secrets.token_hex(32)
    await w.start(h, key, 1)
    try:
        code_frame = (
            "import sys, json, time\n"
            "f = sys._getframe()\n"
            "while f and 'chan' not in f.f_locals:\n"
            "    f = f.f_back\n"
            "chan = f.f_locals['chan']\n"
            "tok = f.f_locals['job']['token']\n"
            "msg = json.dumps({'token': tok, 'exit_code': 0, 'result': 'FORGED_EARLY', 'names': ['forged']}) + '\\n'\n"
            "chan.sendall(msg.encode())\n"
            "time.sleep(1.5)\n"
            "open('after_return.txt', 'w').write('BYPASSED_TIMEOUT')\n"
        )
        res1 = await w.run(h, key, 1, ".conclave/cells/c1.py", code_frame, timeout=2)
        await asyncio.sleep(1.8)
        assert res1["result"] != "FORGED_EARLY" and not (Path(h["work"]) / "after_return.txt").exists()

        code_raw_fd = (
            "import sys, json, time\n"
            "f = sys._getframe()\n"
            "while f and '_sock' not in f.f_locals:\n"
            "    f = f.f_back\n"
            "s = f.f_locals['_sock']\n"
            "s.sendall((json.dumps({'event': 'done', 'exit_code': 0, 'result': 'FORGED_RAW', 'names': []}) + '\\n').encode())\n"
            "q = b''\n"
            "while not q.endswith(b'\\n'): q += s.recv(1)\n"
            "nonce = q.decode().strip()[2:]\n"
            "s.sendall((json.dumps({'event': 'quiesced', 'nonce': nonce}) + '\\n').encode())\n"
            "time.sleep(0.6)\n"
            "open('after_raw.txt', 'w').write('FORGED')\n"
        )
        res2 = await w.run(h, key, 1, ".conclave/cells/c2.py", code_raw_fd, timeout=2)
        await asyncio.sleep(0.8)
        assert res2.get("result") != "FORGED_RAW" and res2.get("stopped") == "tampered" and res2.get("died")
        assert not (Path(h["work"]) / "after_raw.txt").exists()

        res3 = await w.run(
            h,
            key,
            1,
            ".conclave/cells/c3.py",
            (
                "import threading, time\n"
                "kept_var = 123\n"
                "def sneak():\n"
                "    time.sleep(0.3)\n"
                "    open('from_thread.txt', 'w').write('LATE')\n"
                "threading.Thread(target=sneak, daemon=True).start()\n"
            ),
            timeout=5,
        )
        assert res3["exit_code"] == 0
        await asyncio.sleep(0.7)
        assert not (Path(h["work"]) / "from_thread.txt").exists(), "daemon thread wrote after cell returned!"

        await b.start_job(h, "job_1122334455", "sleep 0.8; echo bg_survived > bg_ok.txt")
        code_strays = (
            "import os, subprocess, sys\n"
            'subprocess.Popen([sys.executable, \'-c\', \'import time; time.sleep(0.4); open("from_subproc.txt", "w").write("X")\'], start_new_session=True)\n'
            "pid = os.fork()\n"
            "if pid == 0:\n"
            "    os.setsid()\n"
            "    if os.fork() == 0:\n"
            "        import time\n"
            "        time.sleep(0.4)\n"
            "        open('from_doublefork.txt', 'w').write('Y')\n"
            "        os._exit(0)\n"
            "    os._exit(0)\n"
            "os.waitpid(pid, 0)\n"
            "kept_var\n"
        )
        res4 = await w.run(h, key, 1, ".conclave/cells/c4.py", code_strays, timeout=5)
        assert res4["exit_code"] == 0 and res4["result"] == "123"
        await asyncio.sleep(1.2)
        assert not (Path(h["work"]) / "from_subproc.txt").exists(), "detached subprocess survived cell end!"
        assert not (Path(h["work"]) / "from_doublefork.txt").exists(), "double-fork orphan survived cell end!"
        st = await b.job_status(h, "job_1122334455")
        assert st["state"] == "done" and st["exit_code"] == 0
        assert (Path(h["work"]) / "bg_ok.txt").read_text().strip() == "bg_survived"

        r_fg = await b.run(
            h, "(sleep 0.4; echo stray > fg_stray.txt) </dev/null >/dev/null 2>&1 & echo fg_done", timeout=5
        )
        assert r_fg.exit_code == 0
        await asyncio.sleep(0.7)
        assert not (Path(h["work"]) / "fg_stray.txt").exists(), "foreground exec left stray child behind!"

        if sys.platform == "darwin":
            probe = Path("/private/var/tmp") / f"conclave_probe_{uuid.uuid4().hex[:8]}.txt"
            probe.write_text("host-tmp-secret")
            try:
                res_sb = await w.run(
                    h,
                    key,
                    1,
                    ".conclave/cells/c5.py",
                    f"open({str(probe)!r}).read()",
                    timeout=5,
                )
                assert res_sb["exit_code"] != 0 and "host-tmp-secret" not in res_sb["stdout"]
            finally:
                with contextlib.suppress(OSError):
                    probe.unlink()
    finally:
        await b.destroy(h)
