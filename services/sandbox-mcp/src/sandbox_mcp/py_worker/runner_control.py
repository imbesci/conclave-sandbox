from __future__ import annotations

import contextlib
import json
import os
import signal
import socket
import sys
import time

from sandbox_mcp.py_worker.messages import KEEP_ENV
from sandbox_mcp.py_worker.processes import _children, _runner_seatbelt_pids


class RunnerControl:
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
