from __future__ import annotations

import contextlib
import hmac
import json
import os
import selectors
import shutil
import signal
import socket
import stat
import struct
import sys
import time

from sandbox_mcp.py_worker.messages import KEEP_ENV, MAX_NONCES, MAX_REQUEST, SOCKET, seal, unseal
from sandbox_mcp.py_worker.processes import (
    _children,
    _clear_dir_contents,
    _container_other_pids,
    _runner_seatbelt_pids,
    _sandbox_pids,
    _unlock_tree_safe,
)
from sandbox_mcp.py_worker.streams import _memory_mb, _Stream


class Supervisor:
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

    def start_runner(self) -> None:
        ours, theirs = socket.socketpair(socket.AF_UNIX, socket.SOCK_STREAM)
        ours.set_inheritable(False)
        code = self.cfg["code"].encode()
        boot = (
            "import os,sys;fd,n=int(sys.argv[1]),int(sys.argv[2]);b=b''\n"
            "while len(b)<n:b+=os.read(fd,n-len(b)) or sys.exit(1)\n"
            "g={'__name__':'conclave_runner'};exec(compile(b,'<conclave>','exec'),g);g['runner_main'](fd)"
        )
        python = self.cfg.get("python") or sys.executable
        argv = [
            *self.cfg.get("runner_prefix", []),
            python,
            "-I",
            "-X",
            "utf8",
            "-c",
            boot,
            str(theirs.fileno()),
            str(len(code)),
        ]
        env = {k: os.environ[k] for k in KEEP_ENV if k in os.environ} | self.cfg.get("env", {})
        pid = os.fork()
        if pid == 0:
            try:
                os.setsid()
                os.chdir(self.cfg["work"])
                null = os.open(os.devnull, os.O_RDWR)
                for fd in (0, 1, 2):
                    os.dup2(null, fd)
                keep = theirs.fileno()
                os.set_inheritable(keep, True)
                os.closerange(3, keep)
                os.closerange(keep + 1, 4096)
                self._limits()
                signal.signal(signal.SIGINT, signal.SIG_IGN)
                os.execve(argv[0], argv, env)
            finally:
                os._exit(127)
        theirs.close()
        self.runner, self.runner_stopped, self.chan, self.cells = pid, False, ours, 0
        with contextlib.suppress(OSError):
            init_payload = {
                "prewarm": self.cfg.get("prewarm", []),
                "helpers": self.cfg.get("helpers_code", ""),
            }
            ours.sendall(code + json.dumps(init_payload).encode() + b"\n")

    def _limits(self) -> None:
        import resource

        for name, value in (self.cfg.get("rlimits") or {}).items():
            with contextlib.suppress(ValueError, OSError, AttributeError):
                which = getattr(resource, name)
                hard = resource.getrlimit(which)[1]
                cap = value if hard == resource.RLIM_INFINITY else min(value, hard)
                resource.setrlimit(which, (cap, cap))
        with contextlib.suppress(OSError), open("/proc/self/oom_score_adj", "w") as f:
            f.write("1000")

    def runner_gone(self) -> str:
        """Empty while the runner lives; otherwise why it ended. Also clears away finished children."""
        gone = ""
        while True:
            try:
                pid, status = os.waitpid(-1, os.WNOHANG)
            except ChildProcessError:
                break
            if pid == 0:
                break
            if pid == self.runner:
                sig = os.WTERMSIG(status) if os.WIFSIGNALED(status) else 0
                gone = f"signal {sig}" if sig else f"exit {os.waitstatus_to_exitcode(status)}"
        if gone:
            self._clear_runner()
        elif not self.runner:
            gone = "not running"
        return gone

    def _descendants(self) -> list[int]:
        """Every process spawned by the runner (excluding the runner and supervisor themselves)."""
        me = os.getpid()
        found: list[int] = []
        if self.runner:
            found.extend(_children(self.runner))
        found.extend(_children(me))
        mark = str(self.cfg.get("runner_mark") or "")
        root = str(self.cfg.get("sandbox_root") or "")
        if mark and root:
            found.extend(_runner_seatbelt_pids(mark, root))
        return list(dict.fromkeys(p for p in found if p > 1 and p != me and p != self.runner))

    def _kill_stray_children(self) -> None:
        """Kill every undeclared child process spawned by a cell so nothing keeps running after the cell finishes."""
        for _ in range(3):
            kids = self._descendants()
            if not kids:
                return
            for pid in kids:
                with contextlib.suppress(OSError):
                    os.kill(pid, signal.SIGKILL)
            until = time.monotonic() + 0.25
            while time.monotonic() < until:
                while True:
                    try:
                        pid, _ = os.waitpid(-1, os.WNOHANG)
                        if pid == 0:
                            break
                    except ChildProcessError:
                        break
                alive = []
                for pid in kids:
                    try:
                        os.kill(pid, 0)
                        alive.append(pid)
                    except ProcessLookupError:
                        pass
                    except PermissionError:
                        alive.append(pid)
                if not alive:
                    break
                time.sleep(0.01)

    def _clear_runner(self) -> None:
        if self.runner:
            with contextlib.suppress(OSError):
                os.killpg(self.runner, signal.SIGKILL)
        self._kill_stray_children()
        if self.chan:
            self.chan.close()
        self.runner, self.runner_stopped, self.chan = 0, False, None

    def kill_runner(self) -> None:
        if not self.runner:
            return
        self.signal_runner(signal.SIGKILL)
        with contextlib.suppress(ChildProcessError):
            os.waitpid(self.runner, 0)
        self._clear_runner()

    def signal_runner(self, sig: int) -> None:
        if self.runner:
            with contextlib.suppress(OSError):
                os.killpg(self.runner, sig)
            with contextlib.suppress(OSError):
                os.kill(self.runner, sig)
        if sig == signal.SIGKILL:
            self._kill_stray_children()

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
