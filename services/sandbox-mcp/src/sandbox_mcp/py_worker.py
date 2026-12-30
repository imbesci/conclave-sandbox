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
import shutil
import signal
import socket
import stat
import struct
import sys
import time

SOCKET = "s"
MAX_REQUEST = 4_000_000
MAX_NONCES = 200_000
EXIT_NO_WORKER = 7
EXIT_ENDED = 9
EXIT_CUT = 10
# All the runner inherits. Nothing else from the pod or the machine reaches session code.
KEEP_ENV = (
    "PATH", "HOME", "LANG", "LC_ALL", "TZ", "TMPDIR", "MPLBACKEND", "MPLCONFIGDIR", "PYTHONDONTWRITEBYTECODE",
    "HTTPS_PROXY", "HTTP_PROXY", "NO_PROXY",
)  # fmt: skip

# Connects, hands over one line and prints one line back. Exit code 7 means nothing is listening, so nothing was handed
# over; 9 means ended; 10 means the line was handed over and no answer came, so the work may have been started.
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
    if os.path.exists('ended'):
        sys.exit({EXIT_ENDED})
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
    sys.exit({EXIT_CUT})
sys.exit(0 if got else {EXIT_CUT})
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
    """Every descendant process below ``pid``, on both Linux and macOS."""
    if sys.platform.startswith("linux"):
        parents: dict[int, list[int]] = {}
        for name in os.listdir("/proc"):
            if name.isdigit():
                try:
                    with open(f"/proc/{name}/stat", "rb") as f:
                        parents.setdefault(int(f.read().rpartition(b")")[2].split()[1]), []).append(int(name))
                except (OSError, ValueError, IndexError):
                    continue
        out, todo = [], [pid]
        seen = {pid}
        while todo:
            for p in parents.get(todo.pop(), []):
                if p not in seen:
                    seen.add(p)
                    out.append(p)
                    todo.append(p)
        return out
    if sys.platform == "darwin":
        import ctypes

        libc = ctypes.CDLL(None, use_errno=True)
        libc.proc_listchildpids.argtypes = [ctypes.c_int, ctypes.c_void_p, ctypes.c_int]
        libc.proc_listchildpids.restype = ctypes.c_int
        out, todo, seen = [], [pid], {pid}
        while todo:
            cur = todo.pop()
            n = libc.proc_listchildpids(cur, None, 0)
            if n <= 0:
                continue
            buf = (ctypes.c_int * (n + 16))()
            got = libc.proc_listchildpids(cur, buf, ctypes.sizeof(buf))
            for p in buf[:got]:
                if p > 0 and p not in seen:
                    seen.add(p)
                    out.append(p)
                    todo.append(p)
        return out
    return []


def _runner_seatbelt_pids(mark: str, root: str) -> list[int]:
    """On macOS, find every process confined to THIS runner's seatbelt (even double-forked orphans)."""
    if sys.platform != "darwin" or not mark or not root:
        return []
    import ctypes

    libc = ctypes.CDLL(None, use_errno=True)
    libc.sandbox_check.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int]
    no_report = 0x40000000
    path_filter = 1
    root_b, mark_b = root.encode(), mark.encode()
    count = libc.proc_listallpids(None, 0)
    if count <= 0:
        return []
    pids = (ctypes.c_int * (count + 200))()
    count = libc.proc_listallpids(pids, ctypes.sizeof(pids))
    return [
        p
        for p in pids[:count]
        if p > 1
        and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, root_b) == 1
        and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, mark_b) == 0
        and libc.sandbox_check(p, b"file-read-xattr", path_filter | no_report, mark_b) == 1
    ]


def _sandbox_pids(work: str, root: str) -> list[int]:
    """Every process confined to ``work`` under ``root`` (including detached background jobs)."""
    me = os.getpid()
    if sys.platform == "darwin" and work and root:
        import ctypes

        libc = ctypes.CDLL(None, use_errno=True)
        libc.sandbox_check.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int]
        no_report, path_filter = 0x40000000, 1
        root_b, work_b = root.encode(), work.encode()
        count = libc.proc_listallpids(None, 0)
        if count <= 0:
            return []
        pids = (ctypes.c_int * (count + 200))()
        count = libc.proc_listallpids(pids, ctypes.sizeof(pids))
        return [
            p
            for p in pids[:count]
            if p > 1
            and p != me
            and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, root_b) == 1
            and libc.sandbox_check(p, b"file-read-data", path_filter | no_report, work_b) == 0
        ]
    if sys.platform.startswith("linux") and work and os.path.isdir("/proc"):
        mark = b"HOME=" + work.encode() + b"\0"
        out: list[int] = []
        for name in os.listdir("/proc"):
            if name.isdigit() and int(name) != me:
                with contextlib.suppress(OSError), open(f"/proc/{name}/environ", "rb") as f:
                    if mark in f.read() + b"\0":
                        out.append(int(name))
        return out
    return []


def _container_other_pids() -> list[int]:
    """On Linux containers, every non-zombie user process except PID 1, Docker's keepalive sleep, and ourselves."""
    if not (sys.platform.startswith("linux") and os.path.isdir("/proc")):
        return []
    me = os.getpid()
    keep = {1, me}
    try:
        with open("/proc/1/comm", "rb") as f:
            init_comm = f.read().strip()
    except OSError:
        init_comm = b""

    def read_stat(pid: int) -> tuple[bytes, int]:
        with open(f"/proc/{pid}/stat", "rb") as f:
            rest = f.read().rpartition(b")")[2].split()
        return rest[0], int(rest[1])

    if init_comm != b"sleep":
        for name in sorted(os.listdir("/proc")):
            if not name.isdigit() or name == "1":
                continue
            pid = int(name)
            try:
                _, ppid = read_stat(pid)
                if ppid == 1:
                    with open(f"/proc/{pid}/cmdline", "rb") as f:
                        if f.read() == b"sleep\x00infinity\x00":
                            keep.add(pid)
                            break
            except (OSError, ValueError, IndexError):
                continue

    out: list[int] = []
    for name in os.listdir("/proc"):
        if not name.isdigit():
            continue
        pid = int(name)
        if pid in keep:
            continue
        try:
            state, _ = read_stat(pid)
        except (OSError, ValueError, IndexError):
            continue
        if state != b"Z":
            out.append(pid)
    return out


def _unlock_tree_safe(root: str) -> None:
    """Restore owner rwx on directories under ``root`` without following symlinks."""
    flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW

    def _walk(dir_fd: int) -> None:
        with contextlib.suppress(OSError):
            os.fchmod(dir_fd, 0o700)
        try:
            names = os.listdir(dir_fd)
        except OSError:
            return
        for name in names:
            try:
                st = os.lstat(name, dir_fd=dir_fd)
            except OSError:
                continue
            if stat.S_ISDIR(st.st_mode):
                with contextlib.suppress(OSError):
                    os.chmod(name, 0o700, dir_fd=dir_fd)
                try:
                    sub_fd = os.open(name, flags, dir_fd=dir_fd)
                except OSError:
                    continue
                try:
                    _walk(sub_fd)
                finally:
                    os.close(sub_fd)

    try:
        top_fd = os.open(root, flags)
    except OSError:
        return
    try:
        _walk(top_fd)
    finally:
        os.close(top_fd)


def _clear_dir_contents(path: str) -> None:
    """Remove every entry inside ``path`` (keeping ``path`` itself) without following symlinks."""
    _unlock_tree_safe(path)
    try:
        entries = list(os.scandir(path))
    except OSError:
        return
    for entry in entries:
        with contextlib.suppress(OSError):
            if entry.is_dir(follow_symlinks=False):
                shutil.rmtree(entry.path, ignore_errors=True)
            else:
                os.unlink(entry.path)


def _memory_mb(pid: int, extra_pids: list[int] = ()) -> float:
    all_pids = list(dict.fromkeys([pid, *_children(pid), *extra_pids]))
    if sys.platform.startswith("linux"):
        pages = 0
        for p in all_pids:
            try:
                with open(f"/proc/{p}/statm") as f:
                    fields = f.read().split()
                pages += int(fields[1]) - int(fields[2])  # without what is shared between processes
            except (OSError, ValueError, IndexError):
                continue
        return pages * os.sysconf("SC_PAGE_SIZE") / 1e6
    if sys.platform == "darwin":
        import ctypes

        libc = ctypes.CDLL(None)
        total = 0
        buf = (ctypes.c_uint64 * 64)()
        for p in all_pids:
            try:
                if libc.proc_pid_rusage(p, 0, ctypes.byref(buf)) == 0:
                    total += buf[9]  # ri_phys_footprint
            except (OSError, AttributeError):
                continue
        return total / 1e6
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
        self.ws_mark = str(cfg.get("ws_mark") or "")
        self.limit = int(cfg.get("max_output", 20_000))
        self.seen: set[str] = set()
        self.sel = selectors.DefaultSelector()
        self.runner = 0
        self.runner_stopped = False
        self.chan: socket.socket | None = None
        self.cells = 0
        self.last_cell = ""  # the cell running or run last, and its reply, for a server whose connection was cut
        self.last_reply: dict | None = None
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

    # One cell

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
        stop = ""  # why we are stopping it: time | asked | memory | tampered
        killed_at = asked_at = 0.0
        limit = float(req["timeout"])
        # Cold runner gets 120s to prewarm libraries; a warm runner must acknowledge begin promptly.
        deadline = started + (min(max(limit, 5.0), 15.0) if self.cells else 120.0)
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
                            elif ev == "quiesced" and quiesce_nonce and msg.get("nonce") == quiesce_nonce and pending_done is not None:
                                # Freeze the runner BEFORE killing undeclared children so no rogue thread can
                                # fork after the single cleanup pass; open pipes now prove protocol forgery.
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
                    if not killed_at and _memory_mb(self.runner, self._descendants()) > float(self.cfg.get("memory_mb", 1e9)):
                        stop, killed_at = "memory", now
                        pending_done = None
                        quiesce_nonce = None
                        self.signal_runner(signal.SIGKILL)

        # Fallback freeze + child cleanup if outcome arrived without passing through the quiesced path.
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
            mark_fd = os.open("workspace_mark", os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=conclave_fd)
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
                self._reply(conn, req, {"ok": True, "busy": running, "last_cell": self.last_cell, "reply": self.last_reply})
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
                # Write the ended tombstone BEFORE wiping /work so no server ever reuses this sandbox.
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
                # Ending every process in sight is only right where the backend says all of them are the sandbox's.
                # Anywhere else on Linux it would end everything this user runs.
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
            # The sandbox was thrown away, another worker took over, or the server is gone for good.
            try:
                same = os.stat(SOCKET).st_ino == self.inode
            except OSError:
                same = False
            if not same:
                self.quit()
            if time.monotonic() - self.last_used > quiet:
                self.quit(cleanup=True)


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

    _sock = socket.socket(fileno=fd)
    os.set_inheritable(fd, False)
    null_fd = os.open(os.devnull, os.O_RDWR)
    os.set_inheritable(null_fd, False)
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
            part = _sock.recv(n - len(data))
            if not part:
                os._exit(0)
            data += part
        return data

    def line() -> bytes:
        chunks: list[bytes] = []
        while True:
            part = _sock.recv(65536, socket.MSG_PEEK)
            if not part:
                os._exit(0)
            nl = part.find(b"\n")
            if nl >= 0:
                chunks.append(exactly(nl + 1))
                return b"".join(chunks)
            chunks.append(exactly(len(part)))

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

    init_msg = json.loads(line())
    prewarm_list = init_msg if isinstance(init_msg, list) else list(init_msg.get("prewarm") or [])
    helpers_src = init_msg.get("helpers", "") if isinstance(init_msg, dict) else ""
    helpers_init_error: str | None = None
    if helpers_src:
        try:
            hmod = types.ModuleType("conclave_helpers")
            hmod.__file__ = "<conclave_helpers>"
            exec(compile(helpers_src, "<conclave_helpers>", "exec"), hmod.__dict__)  # noqa: S102
            sys.modules["conclave_helpers"] = hmod
        except Exception as exc:  # noqa: BLE001
            helpers_init_error = f"conclave_helpers failed to initialize: {exc}\n"
    for name in prewarm_list:
        with contextlib.suppress(Exception):
            importlib.import_module(name)
    pandas_display()

    def stream(target: int):
        return open(target, "w", encoding="utf-8", errors="replace", closefd=False, buffering=1)

    out, err, nothing = stream(1), stream(2), open(os.devnull)  # noqa: SIM115
    while True:
        try:
            head, fds, _flags, _addr = socket.recv_fds(_sock, 4, 2)
        except InterruptedError:
            continue
        if not head:
            os._exit(0)
        size = struct.unpack("!I", head + exactly(4 - len(head)) if len(head) < 4 else head)[0]
        job_spec = json.loads(exactly(size))
        cell_path, cell_code, begin_nonce = str(job_spec["cell"]), str(job_spec["code"]), str(job_spec.get("begin") or "")
        del job_spec
        asked = False
        for target, got in zip((1, 2), fds, strict=False):
            os.dup2(got, target)
            os.close(got)
        # The same objects each time, because log handlers hold on to them, unless a cell closed or replaced them.
        out = stream(1) if out.closed else out
        err = stream(2) if err.closed else err
        nothing = open(os.devnull) if nothing.closed else nothing  # noqa: SIM115
        sys.stdin, sys.stdout, sys.stderr = nothing, out, err  # input() finds the end at once instead of waiting
        if helpers_init_error:
            err.write(helpers_init_error)
            helpers_init_error = None
        with contextlib.suppress(OSError):
            os.chdir(work)
        # The runner writes the cell's file, never the supervisor: a link planted here can only fool this sandbox.
        with contextlib.suppress(OSError):
            os.makedirs(os.path.dirname(os.path.join(work, cell_path)), exist_ok=True)
            with open(os.path.join(work, cell_path), "w", encoding="utf-8") as f:
                f.write(cell_code)
        with contextlib.suppress(Exception):
            forget_changed_modules()
        try:
            _sock.sendall(f"begin:{begin_nonce}\n".encode())
            code, result = run(cell_code, cell_path)
        except KeyboardInterrupt:  # it arrived while the cell was already finishing
            code, result = 130, ""
        for s in (out, err):
            with contextlib.suppress(Exception):
                s.flush()
        # Close our write ends of the cell's stdout/stderr pipes BEFORE signaling completion.
        for target in (1, 2):
            with contextlib.suppress(OSError):
                os.dup2(null_fd, target)
        with contextlib.suppress(Exception):
            forget_changed_modules()
        done = {"event": "done", "exit_code": code, "result": result, "names": describe()}
        try:
            _sock.sendall(json.dumps(done, default=str).encode("utf-8", "replace") + b"\n")
            q_line = line().decode("utf-8", "replace").strip()
            q_nonce = q_line[2:] if q_line.startswith("Q:") else ""
            _sock.sendall(json.dumps({"event": "quiesced", "nonce": q_nonce}).encode("utf-8") + b"\n")
        except OSError:
            os._exit(0)
