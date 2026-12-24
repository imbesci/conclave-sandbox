"""The long-lived Python of one session. Standard library only: this file is sent into the sandbox and runs there.

Two processes, so that the code people and agents write never holds the key to the control channel:

* The supervisor owns the key, the control socket and the output pipes. It never runs session code, and other processes
  can't read its memory. It answers only requests signed with the key, refuses replays, and signs its replies, so nothing
  inside the sandbox can feed it code or speak for it.
* The runner executes the cells, one at a time, in one namespace that lasts from cell to cell.

What a cell prints is still only what that cell chose to print. The server records the code it sent, the outcome the
supervisor saw and the labels it keeps itself; none of those come from the runner.

A third, tiny piece (``CLIENT``) runs once per request and only carries bytes between the server and the socket.
"""

from __future__ import annotations

import base64
import contextlib
import hashlib
import hmac
import json
import os
import selectors
import signal
import socket
import struct
import sys
import time

SOCKET = "s"
MAX_REQUEST = 4_000_000
MAX_NONCES = 200_000
EXIT_NO_WORKER = 7
# All the runner inherits. Nothing else from the pod or the machine reaches session code.
KEEP_ENV = (
    "PATH", "HOME", "LANG", "LC_ALL", "TZ", "TMPDIR", "MPLBACKEND", "MPLCONFIGDIR", "PYTHONDONTWRITEBYTECODE",
    "HTTPS_PROXY", "HTTP_PROXY", "NO_PROXY",
)  # fmt: skip

# Connects, hands over one line and prints one line back. Exit code 7 means nothing is listening.
CLIENT = f"""
import os, sys
n = int(sys.argv[2]); data = b''
while len(data) < n:
    part = os.read(0, min(65536, n - len(data)))
    if not part: sys.exit(8)
    data += part
import _socket
try:
    os.chdir(sys.argv[1])
    s = _socket.socket(_socket.AF_UNIX, _socket.SOCK_STREAM); s.connect('{SOCKET}')
except OSError:
    sys.exit({EXIT_NO_WORKER})
try:
    s.sendall(data); got = False
    while True:
        part = s.recv(65536)
        if not part: break
        got = True; view = memoryview(part)
        while view: view = view[os.write(1, view):]
except OSError:
    sys.exit({EXIT_NO_WORKER})
sys.exit(0 if got else {EXIT_NO_WORKER})
""".strip()


def seal(key: bytes, direction: str, body: dict) -> bytes:
    raw = json.dumps(body, separators=(",", ":")).encode()
    mac = hmac.new(key, direction.encode() + b"\0" + raw, hashlib.sha256).hexdigest()
    return json.dumps({"b": base64.b64encode(raw).decode(), "m": mac}).encode() + b"\n"


def unseal(key: bytes, direction: str, line: bytes) -> dict | None:
    """The body of a sealed message, or None if it wasn't sealed with this key for this direction."""
    try:
        outer = json.loads(line)
        raw = base64.b64decode(outer["b"], validate=True)
        mac = str(outer["m"])
    except (ValueError, KeyError, TypeError):
        return None
    good = hmac.new(key, direction.encode() + b"\0" + raw, hashlib.sha256).hexdigest()
    if not hmac.compare_digest(good.encode(), mac.encode("utf-8", "replace")):
        return None
    try:
        body = json.loads(raw)
    except ValueError:
        return None
    return body if isinstance(body, dict) else None


def _hide_memory() -> None:
    """No other process of this user may attach to this one or read its memory, where the key is."""
    try:
        import ctypes

        libc = ctypes.CDLL(None)
        if sys.platform.startswith("linux"):
            libc.prctl(4, 0, 0, 0, 0)  # PR_SET_DUMPABLE
            libc.prctl(36, 1, 0, 0, 0)  # PR_SET_CHILD_SUBREAPER: processes that detach still end up as ours
        elif sys.platform == "darwin":
            libc.ptrace(31, 0, None, 0)  # PT_DENY_ATTACH
    except (OSError, AttributeError):
        pass


def _children(pid: int) -> list[int]:
    """Every process below ``pid``, on Linux. Elsewhere the process group is all we can see from here."""
    if not sys.platform.startswith("linux"):
        return []
    parents: dict[int, list[int]] = {}
    for name in os.listdir("/proc"):
        if name.isdigit():
            try:
                with open(f"/proc/{name}/stat", "rb") as f:
                    parents.setdefault(int(f.read().rpartition(b")")[2].split()[1]), []).append(int(name))
            except (OSError, ValueError, IndexError):
                continue
    out, todo = [], [pid]
    while todo:
        below = parents.get(todo.pop(), [])
        out += below
        todo += below
    return out


def _memory_mb(pid: int) -> float:
    if sys.platform.startswith("linux"):
        pages = 0
        for p in [pid, *_children(pid)]:
            try:
                with open(f"/proc/{p}/statm") as f:
                    fields = f.read().split()
                pages += int(fields[1]) - int(fields[2])  # without what is shared between processes
            except (OSError, ValueError, IndexError):
                continue
        return pages * os.sysconf("SC_PAGE_SIZE") / 1e6
    if sys.platform == "darwin":
        import ctypes

        buf = (ctypes.c_uint64 * 64)()
        try:
            if ctypes.CDLL(None).proc_pid_rusage(pid, 0, ctypes.byref(buf)) == 0:
                return buf[9] / 1e6  # ri_phys_footprint
        except (OSError, AttributeError):
            pass
    return 0.0


class _Stream:
    """One output stream of one cell: keeps the beginning and the end, counts the rest."""

    def __init__(self, fd: int, limit: int) -> None:
        self.fd, self.half = fd, limit // 2
        self.head, self.tail, self.dropped, self.open = b"", b"", 0, True

    def read(self, budget: int = 64) -> bool:
        """Take what is waiting. False once the stream has ended."""
        for _ in range(budget):
            try:
                part = os.read(self.fd, 65536)
            except BlockingIOError:
                return True
            except OSError:
                part = b""
            if not part:
                self.open = False
                return False
            room = self.half - len(self.head)
            if room > 0:
                self.head += part[:room]
                part = part[room:]
            if part:
                both = self.tail + part
                self.tail = both[-self.half :]
                self.dropped += len(both) - len(self.tail)
        return True

    def text(self) -> str:
        middle = f"\n...[{self.dropped} bytes left out]...\n".encode() if self.dropped else b""
        return (self.head + middle + self.tail).decode("utf-8", "replace")

    def forget(self) -> None:
        self.head, self.tail, self.dropped, self.half = b"", b"", 0, 0


class Supervisor:
    def __init__(self, cfg: dict) -> None:
        self.cfg, self.key = cfg, bytes.fromhex(cfg["key"])
        self.gen = int(cfg["gen"])
        self.limit = int(cfg.get("max_output", 20_000))
        self.seen: set[str] = set()
        self.sel = selectors.DefaultSelector()
        self.runner = 0
        self.chan: socket.socket | None = None
        self.cells = 0
        self.lost = ""  # why the last runner went, until the next reply says so
        self.last_used = time.monotonic()
        self.old: list[_Stream] = []
        self.lsock: socket.socket | None = None
        self.inode = 0

    # The runner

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
            python, "-I", "-X", "utf8", "-c", boot, str(theirs.fileno()), str(len(code)),
        ]  # fmt: skip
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
        self.runner, self.chan, self.cells = pid, ours, 0
        with contextlib.suppress(OSError):
            ours.sendall(code + json.dumps(self.cfg.get("prewarm", [])).encode() + b"\n")

    def _limits(self) -> None:
        import resource

        for name, value in (self.cfg.get("rlimits") or {}).items():
            with contextlib.suppress(ValueError, OSError, AttributeError):
                which = getattr(resource, name)
                hard = resource.getrlimit(which)[1]
                cap = value if hard == resource.RLIM_INFINITY else min(value, hard)
                resource.setrlimit(which, (cap, cap))
        with contextlib.suppress(OSError), open("/proc/self/oom_score_adj", "w") as f:
            f.write("1000")  # if memory runs out, the kernel should pick the runner, not the supervisor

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

    def _clear_runner(self) -> None:
        with contextlib.suppress(OSError):
            os.killpg(self.runner, signal.SIGKILL)
        for pid in _children(os.getpid()):  # what had left the group came to us when the runner died
            with contextlib.suppress(OSError):
                os.kill(pid, signal.SIGKILL)
        if self.chan:
            self.chan.close()
        self.runner, self.chan = 0, None

    def kill_runner(self) -> None:
        if not self.runner:
            return
        self.signal_runner(signal.SIGKILL)
        with contextlib.suppress(ChildProcessError):
            os.waitpid(self.runner, 0)
        self._clear_runner()

    def signal_runner(self, sig: int) -> None:
        with contextlib.suppress(OSError):
            os.killpg(self.runner, sig)

    # One cell

    def run_cell(self, conn: socket.socket, req: dict) -> dict:
        started = time.monotonic()
        lost, self.lost = self.lost, ""
        why = self.runner_gone()
        if why:
            lost = lost or (why if self.cells else "")
            self.start_runner()
        pipes = [os.pipe(), os.pipe()]
        streams = []
        for r, _w in pipes:
            os.set_blocking(r, False)
            streams.append(_Stream(r, self.limit))
        token = os.urandom(8).hex()
        head = json.dumps({"cell": req["cell"], "code": req["code"], "token": token}).encode()
        outcome: dict | None = None
        stop = ""  # why we are stopping it: time | asked | memory
        killed_at = asked_at = 0.0
        limit = float(req["timeout"])
        deadline = started + 120  # to start Python and load its libraries; the cell's own limit starts with the cell
        begun = 0.0
        buf = b""
        with selectors.DefaultSelector() as sel:
            try:
                socket.send_fds(self.chan, [struct.pack("!I", len(head))], [w for _r, w in pipes])
                self.chan.sendall(head)
            except OSError:
                pass  # it died just now; the loop below notices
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
                            if not begun and line == b"begin":
                                begun = now
                                deadline = now + limit
                                continue
                            outcome = self._outcome(line, token)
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
                    self.signal_runner(signal.SIGINT)
                if stop and not killed_at and now > asked_at + float(self.cfg.get("grace", 5)):
                    killed_at = now
                    self.signal_runner(signal.SIGKILL)
                if now > next_memory:
                    next_memory = now + 0.5
                    if not killed_at and _memory_mb(self.runner) > float(self.cfg.get("memory_mb", 1e9)):
                        stop, killed_at = "memory", now
                        self.signal_runner(signal.SIGKILL)
        # Everything the cell wrote before it finished is already in the pipes.
        for s in streams:
            s.read()
        out, err = streams[0].text(), streams[1].text()
        for s in streams:
            s.forget()
        # Processes the cell left running may go on writing. Nobody reads it, but they mustn't stall or show up later.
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
            return {**reply, "died": outcome["died"], "exit_code": -9, "cells": 0}
        return {**reply, **outcome}

    @staticmethod
    def _keep(s: _Stream) -> bool:
        if s.open and s.read():
            return True
        with contextlib.suppress(OSError):
            os.close(s.fd)
        return False

    @staticmethod
    def _outcome(line: bytes, token: str) -> dict | None:
        """The runner's report. It comes from the process that runs session code, so only simple, bounded values pass."""
        try:
            got = json.loads(line)
        except ValueError:
            return None
        if not isinstance(got, dict) or got.get("token") != token:
            return None
        code = got.get("exit_code")
        names = got.get("names")
        return {
            "exit_code": code if isinstance(code, int) and -255 <= code <= 255 else 1,
            "result": str(got.get("result") or "")[:20_000],
            "names": [str(n)[:120] for n in names[:40]] if isinstance(names, list) else [],
        }

    # The control socket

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
                self._reply(conn, req, {"ok": True, "busy": running, "cells": self.cells, "alive": bool(self.runner)})
            elif op == "interrupt":
                hit = bool(running) and req.get("cell") in (running, "*")
                self._reply(conn, req, {"ok": True, "busy": running, "hit": hit})
                return "interrupt" if hit else ""
            elif op == "stop":
                self.kill_runner()
                self._reply(conn, req, {"ok": True})
                self.quit()
            elif op == "run":
                if running:
                    self._reply(conn, req, {"ok": False, "busy": running})
                elif not (isinstance(req.get("code"), str) and isinstance(req.get("cell"), str)):
                    self._reply(conn, req, {"ok": False, "error": "bad request"})
                else:
                    self._reply(conn, req, self.run_cell(conn, req))
            else:
                self._reply(conn, req, {"ok": False, "error": "unknown request"})
            self.last_used = time.monotonic()
        return ""

    def _request(self, conn: socket.socket) -> dict | None:
        until = time.monotonic() + 2  # anything in the sandbox may connect; it can't hold us up for longer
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

    def quit(self) -> None:
        self.kill_runner()
        os._exit(0)

    def forever(self) -> None:
        self.sel.register(self.lsock, selectors.EVENT_READ)
        while True:
            if self.sel.select(5):
                self.accept()
                continue
            for s in list(self.old):
                if not self._keep(s):
                    self.old.remove(s)
            if self.runner:
                why = self.runner_gone()
                if why and self.cells:
                    self.start_runner()
                    self.lost = why
            # The sandbox was thrown away, another worker took over, or everyone forgot about us.
            try:
                same = os.stat(SOCKET).st_ino == self.inode
            except OSError:
                same = False
            if not same or time.monotonic() - self.last_used > float(self.cfg.get("max_quiet", 7200)):
                self.quit()


def supervisor_main(cfg: dict) -> None:
    """Start in the background and return once the socket is there, so the command that started us can finish."""
    r, w = os.pipe()
    if os.fork():
        os.close(w)
        ok = os.read(r, 2) == b"ok"
        sys.stdout.write("ready" if ok else "failed")
        sys.stdout.flush()
        os._exit(0 if ok else 1)
    os.setsid()
    if os.fork():
        os._exit(0)
    _hide_memory()
    os.close(r)
    null = os.open(os.devnull, os.O_RDWR)
    for fd in (0, 1, 2):
        os.dup2(null, fd)
    # Behind the shell that started us there may be a pipe someone waits on: hold nothing but our own.
    os.closerange(3, w)
    os.closerange(w + 1, 4096)
    signal.signal(signal.SIGPIPE, signal.SIG_IGN)
    signal.signal(signal.SIGHUP, signal.SIG_IGN)
    signal.signal(signal.SIGINT, signal.SIG_IGN)
    s = Supervisor(cfg)
    s.listen()
    s.start_runner()
    os.write(w, b"ok")
    os.close(w)
    s.forever()


# The runner: everything below runs in the same process as the session's own code.


def runner_main(fd: int) -> None:
    import ast
    import builtins
    import importlib
    import linecache
    import traceback
    import types

    chan = socket.socket(fileno=fd)
    os.set_inheritable(fd, False)
    work = os.getcwd()
    in_cell = asked = False
    sys.dont_write_bytecode = True

    def on_interrupt(_sig, _frame):
        nonlocal asked
        if in_cell:
            raise KeyboardInterrupt
        asked = True

    signal.signal(signal.SIGINT, on_interrupt)
    main = types.ModuleType("__main__")
    main.__builtins__ = builtins
    sys.modules["__main__"] = main
    sys.path.insert(0, work)
    space = main.__dict__
    built_in = set(space)
    files: dict[str, tuple] = {}

    def exactly(n: int) -> bytes:
        data = b""
        while len(data) < n:
            part = chan.recv(n - len(data))
            if not part:
                os._exit(0)
            data += part
        return data

    def line() -> bytes:
        data = b""
        while not data.endswith(b"\n"):
            data += exactly(1)
        return data

    def pandas_display() -> None:
        """Without a terminal pandas cuts wide tables; show what a person would want to read."""
        pd = sys.modules.get("pandas")
        if pd is not None and not getattr(pandas_display, "done", False):
            pandas_display.done = True
            with contextlib.suppress(Exception):
                pd.set_option("display.width", 200, "display.max_columns", 50)

    def forget_changed_modules() -> None:
        """A file in the work folder that changed since it was imported is imported again, as in a new Python.

        Called before and after each cell: after it to note what was imported, before it to see what changed since.
        """
        importlib.invalidate_caches()
        for name, mod in list(sys.modules.items()):
            path = getattr(mod, "__file__", None)
            if name == "__main__" or not isinstance(path, str) or not path.startswith(work + os.sep):
                continue
            try:
                st = os.stat(path)
                now = (st.st_mtime_ns, st.st_size)
            except OSError:
                now = ()
            if files.setdefault(name, now) != now:
                files.pop(name, None)
                sys.modules.pop(name, None)

    def explain(exc: BaseException) -> str:
        """The traceback as a new Python would print it, without our own frames."""
        told = traceback.TracebackException(type(exc), exc, exc.__traceback__)
        told.stack = traceback.StackSummary.from_list([f for f in told.stack if f.filename != "<conclave>"])
        return "".join(told.format())

    def describe() -> list[str]:
        """Names this session has made, newest last, with just enough about each to use it again."""
        out = []
        for name, value in list(space.items()):
            if name.startswith("_") or name in built_in or isinstance(value, types.ModuleType):
                continue
            kind = type(value).__name__
            size = ""
            try:
                shape = getattr(value, "shape", None) if type(value).__module__.split(".")[0] in ("pandas", "numpy") else None
                if isinstance(shape, tuple):
                    size = " " + "x".join(str(int(n)) for n in shape)
                elif type(value) in (list, dict, set, tuple, str):
                    size = f" of {len(value)}"
            except Exception:  # noqa: BLE001, S110 - a description is never worth failing a cell
                pass
            out.append(f"{name} ({kind}{size})")
        return out[-40:]

    def run(code: str, cell: str) -> tuple[int, str]:
        nonlocal in_cell, asked
        path = os.path.join(work, cell)
        space["__file__"] = path
        sys.argv = [path]
        linecache.cache[cell] = (len(code), None, [ln + "\n" for ln in code.split("\n")], cell)
        value = None
        try:
            tree = ast.parse(code, cell)
            last = tree.body.pop() if tree.body and isinstance(tree.body[-1], ast.Expr) else None
            body = compile(tree, cell, "exec")
            tail = compile(ast.Expression(last.value), cell, "eval") if last is not None else None
        except (SyntaxError, ValueError, RecursionError, MemoryError) as exc:
            err.write("".join(traceback.format_exception_only(type(exc), exc)))
            return 1, ""
        try:
            in_cell = True
            if asked:
                raise KeyboardInterrupt
            exec(body, space)  # noqa: S102 - running this code is the whole point
            if tail is not None:
                value = eval(tail, space)
            if value is None:
                return 0, ""
            pandas_display()
            space["_"] = value
            text = value if isinstance(value, str) else repr(value)
            return 0, text if len(text) <= 20_000 else text[:10_000] + "\n...[left out]...\n" + text[-9_900:]
        except SystemExit as exc:
            if exc.code is None or isinstance(exc.code, int):
                return (exc.code or 0) & 0xFF, ""
            err.write(f"{exc.code}\n")
            return 1, ""
        except BaseException as exc:  # noqa: BLE001 - whatever the cell raised is its result
            in_cell = False
            err.write(explain(exc))
            return 130 if isinstance(exc, KeyboardInterrupt) else 1, ""
        finally:
            in_cell = asked = False

    for name in json.loads(line()):
        with contextlib.suppress(Exception):
            importlib.import_module(name)
    pandas_display()

    def stream(target: int):
        return open(target, "w", encoding="utf-8", errors="replace", closefd=False, buffering=1)

    out, err, nothing = stream(1), stream(2), open(os.devnull)  # noqa: SIM115
    while True:
        try:
            head, fds, _flags, _addr = socket.recv_fds(chan, 4, 2)
        except InterruptedError:
            continue
        if not head:
            os._exit(0)
        size = struct.unpack("!I", head + exactly(4 - len(head)) if len(head) < 4 else head)[0]
        job = json.loads(exactly(size))
        asked = False
        for target, got in zip((1, 2), fds, strict=False):
            os.dup2(got, target)
            os.close(got)
        # The same objects each time, because log handlers hold on to them, unless a cell closed or replaced them.
        out = stream(1) if out.closed else out
        err = stream(2) if err.closed else err
        nothing = open(os.devnull) if nothing.closed else nothing  # noqa: SIM115
        sys.stdin, sys.stdout, sys.stderr = nothing, out, err  # input() finds the end at once instead of waiting
        with contextlib.suppress(OSError):
            os.chdir(work)
        # The runner writes the cell's file, never the supervisor: a link planted here can only fool this sandbox.
        with contextlib.suppress(OSError):
            os.makedirs(os.path.dirname(os.path.join(work, job["cell"])), exist_ok=True)
            with open(os.path.join(work, job["cell"]), "w", encoding="utf-8") as f:
                f.write(job["code"])
        with contextlib.suppress(Exception):
            forget_changed_modules()
        try:
            chan.sendall(b"begin\n")
            code, result = run(job["code"], job["cell"])
        except KeyboardInterrupt:  # it arrived while the cell was already finishing
            code, result = 130, ""
        for s in (out, err):
            with contextlib.suppress(Exception):
                s.flush()
        with contextlib.suppress(Exception):
            forget_changed_modules()
        done = {"token": job["token"], "exit_code": code, "result": result, "names": describe()}
        try:
            chan.sendall(json.dumps(done, default=str).encode("utf-8", "replace") + b"\n")
        except OSError:
            os._exit(0)
