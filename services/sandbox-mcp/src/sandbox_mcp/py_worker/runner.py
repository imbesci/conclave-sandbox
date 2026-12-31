from __future__ import annotations

import ast
import builtins
import contextlib
import importlib
import json
import linecache
import os
import signal
import sys
import traceback
import types

from sandbox_mcp.py_worker.runner_channel import _RunnerChannel
from sandbox_mcp.py_worker.runner_names import _describe_names


def _open_output(target: int):
    return open(target, "w", encoding="utf-8", errors="replace", closefd=False, buffering=1)


def _explain(exc: BaseException) -> str:
    """The traceback as a new Python would print it, without our own frames."""
    told = traceback.TracebackException(type(exc), exc, exc.__traceback__)
    told.stack = traceback.StackSummary.from_list([f for f in told.stack if f.filename != "<conclave>"])
    return "".join(told.format())


class _Runner:
    """The Python a session's cells run in: one module, kept from cell to cell."""

    def __init__(self, fd: int) -> None:
        self.channel = _RunnerChannel(fd)
        self.null_fd = os.open(os.devnull, os.O_RDWR)
        os.set_inheritable(self.null_fd, False)
        self.work = os.getcwd()
        self.in_cell = self.asked = self.has_set_display = False
        sys.dont_write_bytecode = True
        signal.signal(signal.SIGINT, self.on_interrupt)
        main = types.ModuleType("__main__")
        main.__builtins__ = builtins
        sys.modules["__main__"] = main
        sys.path.insert(0, self.work)
        self.space = main.__dict__
        self.built_in = set(self.space)
        self.files: dict[str, tuple] = {}
        self.helpers_error: str | None = None

    def on_interrupt(self, _sig, _frame) -> None:
        if self.in_cell:
            raise KeyboardInterrupt
        self.asked = True

    def pandas_display(self) -> None:
        """Without a terminal pandas cuts wide tables; show what a person would want to read."""
        pd = sys.modules.get("pandas")
        if pd is not None and not self.has_set_display:
            self.has_set_display = True
            with contextlib.suppress(Exception):
                pd.set_option("display.width", 200, "display.max_columns", 50)

    def forget_changed_modules(self) -> None:
        """A file in the work folder that changed since it was imported is imported again, as in a new Python.

        Called before and after each cell: after it to note what was imported, before it to see what changed since.
        """
        importlib.invalidate_caches()
        for name, mod in list(sys.modules.items()):
            path = getattr(mod, "__file__", None)
            if name == "__main__" or not isinstance(path, str) or not path.startswith(self.work + os.sep):
                continue
            try:
                st = os.stat(path)
                now = (st.st_mtime_ns, st.st_size)
            except OSError:
                now = ()
            if self.files.setdefault(name, now) != now:
                self.files.pop(name, None)
                sys.modules.pop(name, None)

    def prepare(self) -> None:
        init_msg = json.loads(self.channel.line())
        prewarm_list = init_msg if isinstance(init_msg, list) else list(init_msg.get("prewarm") or [])
        helpers_src = init_msg.get("helpers", "") if isinstance(init_msg, dict) else ""
        if helpers_src:
            try:
                hmod = types.ModuleType("conclave_helpers")
                hmod.__file__ = "<conclave_helpers>"
                exec(compile(helpers_src, "<conclave_helpers>", "exec"), hmod.__dict__)
                sys.modules["conclave_helpers"] = hmod
            except Exception as exc:
                self.helpers_error = f"conclave_helpers failed to initialize: {exc}\n"
        for name in prewarm_list:
            with contextlib.suppress(Exception):
                importlib.import_module(name)
        self.pandas_display()
        self.out, self.err, self.nothing = _open_output(1), _open_output(2), open(os.devnull)

    def begin(self, job: dict, fds: list[int]) -> None:
        self.asked = False
        for target, got in zip((1, 2), fds, strict=False):
            os.dup2(got, target)
            os.close(got)
        self.out = _open_output(1) if self.out.closed else self.out
        self.err = _open_output(2) if self.err.closed else self.err
        self.nothing = open(os.devnull) if self.nothing.closed else self.nothing
        sys.stdin, sys.stdout, sys.stderr = self.nothing, self.out, self.err
        if self.helpers_error:
            self.err.write(self.helpers_error)
            self.helpers_error = None
        with contextlib.suppress(OSError):
            os.chdir(self.work)
        with contextlib.suppress(OSError):
            os.makedirs(os.path.dirname(os.path.join(self.work, job["cell"])), exist_ok=True)
            with open(os.path.join(self.work, job["cell"]), "w", encoding="utf-8") as f:
                f.write(job["code"])
        with contextlib.suppress(Exception):
            self.forget_changed_modules()

    def run(self, code: str, cell: str) -> tuple[int, str]:
        space, err = self.space, self.err
        path = os.path.join(self.work, cell)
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
            self.in_cell = True
            if self.asked:
                raise KeyboardInterrupt
            exec(body, space)
            if tail is not None:
                value = eval(tail, space)
            if value is None:
                return 0, ""
            self.pandas_display()
            space["_"] = value
            text = value if isinstance(value, str) else repr(value)
            return 0, text if len(text) <= 20_000 else text[:10_000] + "\n...[left out]...\n" + text[-9_900:]
        except SystemExit as exc:
            if exc.code is None or isinstance(exc.code, int):
                return (exc.code or 0) & 0xFF, ""
            err.write(f"{exc.code}\n")
            return 1, ""
        except BaseException as exc:
            self.in_cell = False
            err.write(_explain(exc))
            return 130 if isinstance(exc, KeyboardInterrupt) else 1, ""
        finally:
            self.in_cell = self.asked = False

    def finish(self, code: int, result: str) -> None:
        for s in (self.out, self.err):
            with contextlib.suppress(Exception):
                s.flush()
        for target in (1, 2):
            with contextlib.suppress(OSError):
                os.dup2(self.null_fd, target)
        with contextlib.suppress(Exception):
            self.forget_changed_modules()
        names = _describe_names(self.space, self.built_in)
        self.channel.report({"event": "done", "exit_code": code, "result": result, "names": names})


def runner_main(fd: int) -> None:
    runner = _Runner(fd)
    _sock = runner.channel.sock
    runner.prepare()
    while True:
        try:
            job, fds = runner.channel.next_job()
        except InterruptedError:
            continue
        runner.begin(job, fds)
        try:
            _sock.sendall(f"begin:{job['begin']}\n".encode())
            code, result = runner.run(job["code"], job["cell"])
        except KeyboardInterrupt:
            code, result = 130, ""
        runner.finish(code, result)
