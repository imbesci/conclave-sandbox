from __future__ import annotations

import contextlib
import json
import os
import signal
import socket
import struct
import sys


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
                shape = (
                    getattr(value, "shape", None)
                    if type(value).__module__.split(".")[0] in ("pandas", "numpy")
                    else None
                )
                if isinstance(shape, tuple):
                    size = " " + "x".join(str(int(n)) for n in shape)
                elif type(value) in (list, dict, set, tuple, str):
                    size = f" of {len(value)}"
            except Exception:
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
            exec(body, space)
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
        except BaseException as exc:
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
            exec(compile(helpers_src, "<conclave_helpers>", "exec"), hmod.__dict__)
            sys.modules["conclave_helpers"] = hmod
        except Exception as exc:
            helpers_init_error = f"conclave_helpers failed to initialize: {exc}\n"
    for name in prewarm_list:
        with contextlib.suppress(Exception):
            importlib.import_module(name)
    pandas_display()

    def stream(target: int):
        return open(target, "w", encoding="utf-8", errors="replace", closefd=False, buffering=1)

    out, err, nothing = stream(1), stream(2), open(os.devnull)
    while True:
        try:
            head, fds, _flags, _addr = socket.recv_fds(_sock, 4, 2)
        except InterruptedError:
            continue
        if not head:
            os._exit(0)
        size = struct.unpack("!I", head + exactly(4 - len(head)) if len(head) < 4 else head)[0]
        job_spec = json.loads(exactly(size))
        cell_path, cell_code, begin_nonce = (
            str(job_spec["cell"]),
            str(job_spec["code"]),
            str(job_spec.get("begin") or ""),
        )
        del job_spec
        asked = False
        for target, got in zip((1, 2), fds, strict=False):
            os.dup2(got, target)
            os.close(got)
        out = stream(1) if out.closed else out
        err = stream(2) if err.closed else err
        nothing = open(os.devnull) if nothing.closed else nothing
        sys.stdin, sys.stdout, sys.stderr = nothing, out, err
        if helpers_init_error:
            err.write(helpers_init_error)
            helpers_init_error = None
        with contextlib.suppress(OSError):
            os.chdir(work)
        with contextlib.suppress(OSError):
            os.makedirs(os.path.dirname(os.path.join(work, cell_path)), exist_ok=True)
            with open(os.path.join(work, cell_path), "w", encoding="utf-8") as f:
                f.write(cell_code)
        with contextlib.suppress(Exception):
            forget_changed_modules()
        try:
            _sock.sendall(f"begin:{begin_nonce}\n".encode())
            code, result = run(cell_code, cell_path)
        except KeyboardInterrupt:
            code, result = 130, ""
        for s in (out, err):
            with contextlib.suppress(Exception):
                s.flush()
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
