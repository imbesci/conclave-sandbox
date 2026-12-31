from __future__ import annotations

import contextlib
import hmac
import json
import os
import selectors
import signal
import socket
import stat
import struct
import time

from sandbox_mcp.py_worker.streams import _memory_mb, _Stream


class CellRuns:
    def _wait_for_cell(
        self,
        conn: socket.socket,
        req: dict,
        pipes,
        streams,
        begin_marker,
        head,
        pending_done: dict | None,
        quiesce_nonce: str | None,
        outcome: dict | None,
        stop,
        killed_at,
        asked_at,
        limit,
        deadline,
    ):
        begun = 0.0
        buf = b""
        with selectors.DefaultSelector() as sel:
            try:
                socket.send_fds(self.chan, [struct.pack("!I", len(head))], [w for _r, w in pipes])
                self.chan.sendall(head)
            except OSError:
                pass
            for _r, w in pipes:
                os.close(w)
            for s in streams:
                sel.register(s.fd, selectors.EVENT_READ, s)
            for s in self.old:
                sel.register(s.fd, selectors.EVENT_READ, s)
            sel.register(self.chan, selectors.EVENT_READ, "done")
            sel.register(self.lsock, selectors.EVENT_READ, "new")
            sel.register(conn, selectors.EVENT_READ, "client")
            next_memory = 0.0
            while outcome is None:
                now = time.monotonic()
                for key, _ in sel.select(0.2):
                    if isinstance(key.data, _Stream):
                        if not key.data.read():
                            sel.unregister(key.data.fd)
                    elif key.data == "done":
                        try:
                            part = self.chan.recv(65536)
                        except OSError:
                            part = b""
                        if not part:
                            sel.unregister(self.chan)
                            continue
                        buf += part
                        while b"\n" in buf and outcome is None:
                            line, buf = buf.split(b"\n", 1)
                            if not begun and line == begin_marker:
                                begun = now
                                deadline = now + limit
                                continue
                            msg = self._parse_runner_msg(line)
                            if not msg:
                                continue
                            ev = msg.get("event")
                            if ev == "done" and quiesce_nonce is None:
                                pending_done = self._outcome(msg)
                                if pending_done is not None:
                                    quiesce_nonce = os.urandom(8).hex()
                                    with contextlib.suppress(OSError):
                                        self.chan.sendall(f"Q:{quiesce_nonce}\n".encode())
                            elif (
                                ev == "quiesced"
                                and quiesce_nonce
                                and msg.get("nonce") == quiesce_nonce
                                and pending_done is not None
                            ):
                                if self.runner:
                                    with contextlib.suppress(OSError):
                                        os.kill(self.runner, signal.SIGSTOP)
                                        self.runner_stopped = True
                                self._kill_stray_children()
                                for s in streams:
                                    s.read()
                                if streams[0].open or streams[1].open:
                                    stop, killed_at = "tampered", now
                                    self.runner_stopped = False
                                    self.signal_runner(signal.SIGKILL)
                                    pending_done = None
                                    quiesce_nonce = None
                                    break
                                outcome = pending_done
                        if len(buf) > 1_000_000:
                            buf = b""
                    elif key.data == "new":
                        if self.accept(running=req["cell"]) == "interrupt" and not stop:
                            stop, asked_at = "asked", now
                            self.signal_runner(signal.SIGINT)
                    elif key.data == "client":
                        try:
                            gone = conn.recv(4096) == b""
                        except OSError:
                            gone = True
                        if gone:
                            sel.unregister(conn)
                            if not stop:
                                stop, asked_at = "asked", now
                                self.signal_runner(signal.SIGINT)
                if outcome is not None:
                    break
                why = self.runner_gone()
                if why:
                    outcome = {"died": why}
                    break
                now = time.monotonic()
                if not stop and now > deadline:
                    stop, asked_at = "time", now
                    pending_done = None
                    quiesce_nonce = None
                    self.signal_runner(signal.SIGINT)
                if stop and not killed_at and now > asked_at + float(self.cfg.get("grace", 5)):
                    killed_at = now
                    self.signal_runner(signal.SIGKILL)
                if now > next_memory:
                    next_memory = now + 0.5
                    if not killed_at and _memory_mb(self.runner, self._descendants()) > float(
                        self.cfg.get("memory_mb", 1e9)
                    ):
                        stop, killed_at = "memory", now
                        pending_done = None
                        quiesce_nonce = None
                        self.signal_runner(signal.SIGKILL)
        return outcome, stop, begun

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
        pending_done: dict | None = None
        quiesce_nonce: str | None = None
        outcome: dict | None = None
        stop = ""
        killed_at = asked_at = 0.0
        limit = float(req["timeout"])
        deadline = started + (min(max(limit, 5.0), 15.0) if self.cells else 120.0)
        outcome, stop, begun = self._wait_for_cell(
            conn,
            req,
            pipes,
            streams,
            begin_marker,
            head,
            pending_done,
            quiesce_nonce,
            outcome,
            stop,
            killed_at,
            asked_at,
            limit,
            deadline,
        )

        return self._finish_cell_reply(started, lost, streams, outcome, stop, begun)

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
