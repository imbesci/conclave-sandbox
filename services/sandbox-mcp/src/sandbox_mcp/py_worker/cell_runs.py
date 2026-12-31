from __future__ import annotations

import contextlib
import hmac
import json
import os
import signal
import socket
import stat
import time

from sandbox_mcp.py_worker.cell_watch import _CellWatch
from sandbox_mcp.py_worker.streams import _Stream


class CellRuns:
    def _finish_cell_reply(self, started, lost, streams, outcome: dict | None, stop, begun) -> dict:
        if "died" not in outcome and self.runner and not self.runner_stopped:
            with contextlib.suppress(OSError):
                os.kill(self.runner, signal.SIGSTOP)
                self.runner_stopped = True
            self._kill_stray_children()

        for s in streams:
            s.read()
        out, err = streams[0].text(), streams[1].text()
        for s in streams:
            s.forget()
        self.old = [s for s in [*self.old, *streams] if self._keep(s)]
        self.cells += 1
        reply = {
            "ok": True,
            "stdout": out,
            "stderr": err,
            "stopped": stop,
            "lost_before": lost,
            "seconds": round(time.monotonic() - (begun or started), 3),
            "cells": self.cells,
        }
        if "died" in outcome:
            self.start_runner()
            self.last_reply = {**reply, "died": outcome["died"], "exit_code": -9, "cells": 0}
        else:
            self.last_reply = {**reply, **outcome}
        return self.last_reply

    def run_cell(self, conn: socket.socket, req: dict) -> dict:
        started = time.monotonic()
        self.last_cell, self.last_reply = req["cell"], None
        lost, self.lost = self.lost, ""
        why = self.runner_gone()
        if why:
            lost = lost or (why if self.cells else "")
            self.start_runner()
        elif self.runner_stopped:
            with contextlib.suppress(OSError):
                os.kill(self.runner, signal.SIGCONT)
            self.runner_stopped = False
        pipes = [os.pipe(), os.pipe()]
        streams = []
        for r, _w in pipes:
            os.set_blocking(r, False)
            streams.append(_Stream(r, self.limit))
        begin_nonce = os.urandom(8).hex()
        begin_marker = f"begin:{begin_nonce}".encode()
        head = json.dumps({"cell": req["cell"], "code": req["code"], "begin": begin_nonce}).encode()
        limit = float(req["timeout"])
        deadline = started + (min(max(limit, 5.0), 15.0) if self.cells else 120.0)
        watch = _CellWatch(self, conn, req["cell"], streams, begin_marker, limit, deadline)
        watch.run(pipes, head)
        return self._finish_cell_reply(started, lost, streams, watch.outcome, watch.stop, watch.begun)

    @staticmethod
    def _keep(s: _Stream) -> bool:
        if s.open and s.read():
            return True
        with contextlib.suppress(OSError):
            os.close(s.fd)
        return False

    @staticmethod
    def _parse_runner_msg(line: bytes) -> dict | None:
        try:
            got = json.loads(line)
        except ValueError:
            return None
        return got if isinstance(got, dict) else None

    @staticmethod
    def _outcome(got: dict) -> dict | None:
        """The runner's report. It comes from the process that runs session code, so only simple, bounded values pass."""
        code = got.get("exit_code")
        names = got.get("names")
        return {
            "exit_code": code if isinstance(code, int) and -255 <= code <= 255 else 1,
            "result": str(got.get("result") or "")[:20_000],
            "names": [str(n)[:120] for n in names[:40]] if isinstance(names, list) else [],
        }

    def _mark_intact(self) -> bool:
        """True iff this sandbox's workspace marker file still matches the secret token written at creation."""
        if not self.ws_mark:
            return True
        work = str(self.cfg.get("work") or "")
        if not work:
            return False
        work_fd = conclave_fd = mark_fd = -1
        try:
            flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
            work_fd = os.open(work, flags)
            conclave_fd = os.open(".conclave", flags, dir_fd=work_fd)
            mark_fd = os.open(
                "workspace_mark", os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=conclave_fd
            )
            st = os.fstat(mark_fd)
            if not stat.S_ISREG(st.st_mode) or st.st_size > 256:
                return False
            actual = os.read(mark_fd, 256).decode("utf-8", "replace").strip()
            return hmac.compare_digest(actual, self.ws_mark)
        except OSError:
            return False
        finally:
            for fd in (mark_fd, conclave_fd, work_fd):
                if fd >= 0:
                    with contextlib.suppress(OSError):
                        os.close(fd)
