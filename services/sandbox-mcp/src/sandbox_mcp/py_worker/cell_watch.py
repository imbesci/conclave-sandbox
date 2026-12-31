from __future__ import annotations

import contextlib
import os
import selectors
import signal
import socket
import struct
import time

from sandbox_mcp.py_worker.streams import _memory_mb, _Stream


class _CellWatch:
    """One running cell, watched until its runner reports, dies, or has to be stopped."""

    def __init__(
        self,
        worker,
        conn: socket.socket,
        cell: str,
        streams,
        begin_marker: bytes,
        limit: float,
        deadline: float,
    ) -> None:
        self.worker, self.conn, self.cell, self.streams = worker, conn, cell, streams
        self.begin_marker, self.limit, self.deadline = begin_marker, limit, deadline
        self.outcome: dict | None = None
        self.pending_done: dict | None = None
        self.quiesce_nonce: str | None = None
        self.stop = ""
        self.begun = self.asked_at = self.killed_at = self.next_memory = self.now = 0.0
        self.buf = b""

    def run(self, pipes, head: bytes) -> None:
        with selectors.DefaultSelector() as sel:
            self._send_cell(pipes, head)
            self._listen(sel)
            while self.outcome is None:
                self.now = time.monotonic()
                for key, _ in sel.select(0.2):
                    self._handle(sel, key)
                if self.outcome is not None:
                    break
                why = self.worker.runner_gone()
                if why:
                    self.outcome = {"died": why}
                    break
                self._check_limits()

    def _send_cell(self, pipes, head: bytes) -> None:
        try:
            socket.send_fds(self.worker.chan, [struct.pack("!I", len(head))], [w for _r, w in pipes])
            self.worker.chan.sendall(head)
        except OSError:
            pass
        for _r, w in pipes:
            os.close(w)

    def _listen(self, sel: selectors.BaseSelector) -> None:
        for s in self.streams:
            sel.register(s.fd, selectors.EVENT_READ, s)
        for s in self.worker.old:
            sel.register(s.fd, selectors.EVENT_READ, s)
        sel.register(self.worker.chan, selectors.EVENT_READ, "done")
        sel.register(self.worker.lsock, selectors.EVENT_READ, "new")
        sel.register(self.conn, selectors.EVENT_READ, "client")

    def _handle(self, sel: selectors.BaseSelector, key: selectors.SelectorKey) -> None:
        if isinstance(key.data, _Stream):
            if not key.data.read():
                sel.unregister(key.data.fd)
        elif key.data == "done":
            self._read_runner(sel)
        elif key.data == "new":
            if self.worker.accept(running=self.cell) == "interrupt" and not self.stop:
                self._ask_to_stop("asked")
        elif key.data == "client":
            try:
                gone = self.conn.recv(4096) == b""
            except OSError:
                gone = True
            if gone:
                sel.unregister(self.conn)
                if not self.stop:
                    self._ask_to_stop("asked")

    def _ask_to_stop(self, why: str) -> None:
        self.stop, self.asked_at = why, self.now
        self.worker.signal_runner(signal.SIGINT)

    def _forget_report(self) -> None:
        self.pending_done = None
        self.quiesce_nonce = None

    def _read_runner(self, sel: selectors.BaseSelector) -> None:
        try:
            part = self.worker.chan.recv(65536)
        except OSError:
            part = b""
        if not part:
            sel.unregister(self.worker.chan)
            return
        self.buf += part
        while b"\n" in self.buf and self.outcome is None:
            line, self.buf = self.buf.split(b"\n", 1)
            if not self.begun and line == self.begin_marker:
                self.begun = self.now
                self.deadline = self.now + self.limit
                continue
            msg = self.worker._parse_runner_msg(line)
            if msg and self._is_tampered(msg):
                break
        if len(self.buf) > 1_000_000:
            self.buf = b""

    def _is_tampered(self, msg: dict) -> bool:
        """Takes in one report. True when output is still open although the runner said it had stopped."""
        ev = msg.get("event")
        if ev == "done" and self.quiesce_nonce is None:
            self.pending_done = self.worker._outcome(msg)
            if self.pending_done is not None:
                self.quiesce_nonce = os.urandom(8).hex()
                with contextlib.suppress(OSError):
                    self.worker.chan.sendall(f"Q:{self.quiesce_nonce}\n".encode())
        elif (
            ev == "quiesced"
            and self.quiesce_nonce
            and msg.get("nonce") == self.quiesce_nonce
            and self.pending_done is not None
        ):
            return self._settle()
        return False

    def _settle(self) -> bool:
        worker = self.worker
        if worker.runner:
            with contextlib.suppress(OSError):
                os.kill(worker.runner, signal.SIGSTOP)
                worker.runner_stopped = True
        worker._kill_stray_children()
        for s in self.streams:
            s.read()
        if self.streams[0].open or self.streams[1].open:
            self.stop, self.killed_at = "tampered", self.now
            worker.runner_stopped = False
            worker.signal_runner(signal.SIGKILL)
            self._forget_report()
            return True
        self.outcome = self.pending_done
        return False

    def _check_limits(self) -> None:
        now = self.now = time.monotonic()
        cfg = self.worker.cfg
        if not self.stop and now > self.deadline:
            self._forget_report()
            self._ask_to_stop("time")
        if self.stop and not self.killed_at and now > self.asked_at + float(cfg.get("grace", 5)):
            self.killed_at = now
            self.worker.signal_runner(signal.SIGKILL)
        if now > self.next_memory:
            self.next_memory = now + 0.5
            if not self.killed_at and _memory_mb(self.worker.runner, self.worker._descendants()) > float(
                cfg.get("memory_mb", 1e9)
            ):
                self.stop, self.killed_at = "memory", now
                self._forget_report()
                self.worker.signal_runner(signal.SIGKILL)
