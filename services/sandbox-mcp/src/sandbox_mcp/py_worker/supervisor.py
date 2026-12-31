from __future__ import annotations

import contextlib
import os
import selectors
import shutil
import signal
import socket
import sys
import time

from sandbox_mcp.py_worker.cell_runs import CellRuns
from sandbox_mcp.py_worker.messages import MAX_NONCES, MAX_REQUEST, SOCKET, seal, unseal
from sandbox_mcp.py_worker.processes import (
    _clear_dir_contents,
    _container_other_pids,
    _sandbox_pids,
    _unlock_tree_safe,
)
from sandbox_mcp.py_worker.runner_control import RunnerControl
from sandbox_mcp.py_worker.streams import _Stream


class Supervisor(RunnerControl, CellRuns):
    def __init__(self, cfg: dict) -> None:
        self.cfg, self.key = cfg, bytes.fromhex(cfg["key"])
        self.gen = int(cfg["gen"])
        self.ws_mark = str(cfg.get("ws_mark") or "")
        self.limit = int(cfg.get("max_output", 20_000))
        self.seen: set[str] = set()
        self.sel = selectors.DefaultSelector()
        self.runner = 0
        self.runner_stopped = False
        self.chan: socket.socket | None = None
        self.cells = 0
        self.last_cell = ""
        self.last_reply: dict | None = None
        self.lost = ""
        self.last_used = time.monotonic()
        self.old: list[_Stream] = []
        self.lsock: socket.socket | None = None
        self.inode = 0

    def accept(self, running: str = "") -> str:
        """Serve one connection. While a cell runs, only "how are you" and "stop that" are answered."""
        try:
            conn, _ = self.lsock.accept()
        except OSError:
            return ""
        with conn:
            req = self._request(conn)
            if req is None:
                return ""
            op = req.get("op")
            if op == "ping":
                self._reply(
                    conn,
                    req,
                    {
                        "ok": True,
                        "busy": running,
                        "cells": self.cells,
                        "alive": bool(self.runner),
                        "mark_ok": self._mark_intact(),
                    },
                )
            elif op == "interrupt":
                hit = bool(running) and req.get("cell") in (running, "*")
                self._reply(conn, req, {"ok": True, "busy": running, "hit": hit})
                return "interrupt" if hit else ""
            elif op == "last":
                self._reply(
                    conn,
                    req,
                    {"ok": True, "busy": running, "last_cell": self.last_cell, "reply": self.last_reply},
                )
            elif op == "stop":
                self.kill_runner()
                self._reply(conn, req, {"ok": True})
                self.quit()
            elif op == "run":
                if running:
                    self._reply(conn, req, {"ok": False, "busy": running})
                elif not (isinstance(req.get("code"), str) and isinstance(req.get("cell"), str)):
                    self._reply(conn, req, {"ok": False, "error": "bad request"})
                elif not self._mark_intact():
                    self._reply(conn, req, {"ok": False, "workspace_lost": True})
                else:
                    self._reply(conn, req, self.run_cell(conn, req))
            else:
                self._reply(conn, req, {"ok": False, "error": "unknown request"})
            self.last_used = time.monotonic()
        return ""

    def _request(self, conn: socket.socket) -> dict | None:
        until = time.monotonic() + 2
        data = b""
        try:
            while not data.endswith(b"\n"):
                conn.settimeout(max(0.01, until - time.monotonic()))
                part = conn.recv(262_144)
                if not part or len(data) > MAX_REQUEST:
                    return None
                data += part
        except OSError:
            return None
        req = unseal(self.key, "request", data)
        if not req or req.get("gen") != self.gen:
            return None
        nonce = req.get("nonce")
        if not isinstance(nonce, str) or len(nonce) != 32 or nonce in self.seen:
            return None
        if len(self.seen) >= MAX_NONCES:
            self.quit()
        self.seen.add(nonce)
        return req

    def _reply(self, conn: socket.socket, req: dict, body: dict) -> None:
        with contextlib.suppress(OSError):
            conn.settimeout(30)
            conn.sendall(seal(self.key, "reply", {**body, "nonce": req["nonce"], "gen": self.gen}))

    def listen(self) -> None:
        os.makedirs(self.cfg["control"], mode=0o700, exist_ok=True)
        os.chdir(self.cfg["control"])
        with contextlib.suppress(FileNotFoundError):
            os.unlink(SOCKET)
        self.lsock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        self.lsock.bind(SOCKET)
        os.chmod(SOCKET, 0o600)
        self.lsock.listen(16)
        with open("pid", "w") as f:
            f.write(str(os.getpid()))
        self.inode = os.stat(SOCKET).st_ino

    def quit(self, *, cleanup: bool = False) -> None:
        self.kill_runner()
        if cleanup:
            if self.lsock is not None:
                with contextlib.suppress(OSError):
                    self.lsock.close()
                self.lsock = None
            work = str(self.cfg.get("work") or "")
            root = str(self.cfg.get("sandbox_root") or "")
            control = str(self.cfg.get("control") or "")
            cleanup_dir = str(self.cfg.get("cleanup_dir") or "")
            if cleanup_dir:
                for _ in range(3):
                    strays = _sandbox_pids(work, root)
                    if not strays:
                        break
                    for pid in strays:
                        with contextlib.suppress(OSError):
                            os.kill(pid, signal.SIGKILL)
                    time.sleep(0.05)
                with contextlib.suppress(OSError):
                    os.chdir("/")
                _unlock_tree_safe(cleanup_dir)
                shutil.rmtree(cleanup_dir, ignore_errors=True)
            elif self.cfg.get("cleanup_work") and work:
                if control:
                    with contextlib.suppress(OSError):
                        os.makedirs(control, mode=0o700, exist_ok=True)
                        fd = os.open(
                            os.path.join(control, "ended"),
                            os.O_CREAT | os.O_WRONLY | os.O_TRUNC | os.O_NOFOLLOW,
                            0o600,
                        )
                        try:
                            os.write(fd, b"quiet\n")
                        finally:
                            os.close(fd)
                    for name in (SOCKET, "pid"):
                        with contextlib.suppress(OSError):
                            os.unlink(os.path.join(control, name))
                alone = bool(self.cfg.get("own_pids")) and sys.platform.startswith("linux")
                for _ in range(3):
                    strays = _container_other_pids() if alone else _sandbox_pids(work, root)
                    if not strays:
                        break
                    for pid in strays:
                        with contextlib.suppress(OSError):
                            os.kill(pid, signal.SIGKILL)
                    time.sleep(0.05)
                _clear_dir_contents(work)
        os._exit(0)

    def forever(self) -> None:
        self.sel.register(self.lsock, selectors.EVENT_READ)
        self.last_used = time.monotonic()
        quiet = max(0.5, float(self.cfg.get("max_quiet", 180.0)))
        poll_s = min(5.0, max(0.2, quiet / 4.0))
        while True:
            if self.sel.select(poll_s):
                self.accept()
            for s in list(self.old):
                if not self._keep(s):
                    self.old.remove(s)
            if self.runner:
                why = self.runner_gone()
                if why and self.cells:
                    self.start_runner()
                    self.lost = why
            try:
                same = os.stat(SOCKET).st_ino == self.inode
            except OSError:
                same = False
            if not same:
                self.quit()
            if time.monotonic() - self.last_used > quiet:
                self.quit(cleanup=True)
