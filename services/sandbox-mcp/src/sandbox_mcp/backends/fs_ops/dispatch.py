from __future__ import annotations

import base64
import contextlib
import os
import stat
from typing import Any

from sandbox_mcp.backends.fs_ops.batches import pack_batch, unpack_batch
from sandbox_mcp.backends.fs_ops.hashing import hash_file, read_part_checked, scan_work
from sandbox_mcp.backends.fs_ops.jobs import list_jobs, start_job, stop_processes_proc
from sandbox_mcp.backends.fs_ops.marks import check_mark, write_mark
from sandbox_mcp.backends.fs_ops.transfers import (
    extract_tar,
    get_file,
    list_files,
    pack_tar,
    place_file,
    put_single,
)


def unlock_tree_safe(root_dir: str) -> None:
    """Make non-symlink directories inside ``root_dir`` owner-writable so ``rmtree`` can wipe chmod-0500/0000 trees."""
    with contextlib.suppress(OSError):
        os.chmod(root_dir, 0o700)

    def walk(dfd: int) -> None:
        try:
            with os.scandir(dfd) as it:
                names = [e.name for e in it]
        except OSError:
            return
        for name in names:
            try:
                st = os.lstat(name, dir_fd=dfd)
            except OSError:
                continue
            if stat.S_ISDIR(st.st_mode):
                with contextlib.suppress(OSError):
                    os.chmod(name, 0o700, dir_fd=dfd)
                try:
                    sub = os.open(name, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=dfd)
                except OSError:
                    continue
                try:
                    walk(sub)
                finally:
                    os.close(sub)

    try:
        root_fd = os.open(root_dir, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
    except OSError:
        return
    try:
        walk(root_fd)
    finally:
        os.close(root_fd)


def dispatch_remote(op: str, args: dict[str, Any]) -> Any:
    """Remote CLI entry point executed inside container/pod sandboxes (cwd is work dir)."""
    if op == "write_mark":
        write_mark(".", args["mark"])
        return {"ok": True}
    if op == "check_mark":
        return {"verdict": check_mark(".", args.get("ctl", ""), args.get("expected", ""))}
    if op == "stop_processes":
        return {"left": stop_processes_proc()}
    if op == "put_single":
        put_single(".", args["rel"], base64.b64decode(args["b64"]))
        return {"ok": True}
    if op == "append_chunk":
        with open(args["rel"], "ab") as f:
            f.write(base64.b64decode(args["b64"]))
        return {"ok": True}
    if op == "place_file":
        place_file(
            ".", args["src"], args["rel"], mtime_ns=int(args.get("mt", 0)), mode=int(args.get("mode", 0))
        )
        return {"ok": True}
    if op == "get_file":
        return {"b64": base64.b64encode(get_file(".", args["rel"], int(args["limit"]))).decode("ascii")}
    if op == "list_files":
        return {"files": list_files(".", args["rel"])}
    if op == "extract_tar":
        extract_tar(".", args["rel"])
        return {"ok": True}
    if op == "pack_tar":
        return pack_tar(".", int(args["limit"]), int(args["most"]))
    if op == "read_part":
        fd = os.open(args["rel"], os.O_RDONLY | os.O_NOFOLLOW)
        try:
            os.lseek(fd, int(args["start"]), 0)
            chunk = os.read(fd, int(args["size"]))
        finally:
            os.close(fd)
        return {"b64": base64.b64encode(chunk).decode("ascii")}
    if op == "scan_work":
        return scan_work(
            ".",
            args["known"],
            max_files=int(args["max_files"]),
            max_file_bytes=int(args["max_file_bytes"]),
            interim=bool(args["interim"]),
            check_open=bool(args["check_open"]),
            own_paths=set(args.get("own_paths") or ()),
            settle_ns=int(args["settle_ns"]),
            expected_mark=str(args.get("expected_mark") or ""),
            control_dir=str(args.get("control_dir") or ""),
            do_hash=True,
        )
    if op == "hash_file":
        res = hash_file(".", args["rel"], int(args["exp_sz"]), int(args["exp_mt"]), int(args["limit"]))
        return {"result": res}
    if op == "read_part_checked":
        chunk = read_part_checked(
            ".", args["rel"], int(args["off"]), int(args["sz"]), int(args["exp_sz"]), int(args["exp_mt"])
        )
        return {"b64": None if chunk is None else base64.b64encode(chunk).decode("ascii")}
    if op == "pack_batch":
        return {"b64": base64.b64encode(pack_batch(".", args["items"])).decode("ascii")}
    if op == "unpack_batch":
        unpack_batch(".", args["meta"], base64.b64decode(args["tar"]))
        return {"ok": True}
    if op == "start_job":
        start_job(".", args["job"], args["command"])
        return {"ok": True}
    if op == "list_jobs":
        return {"jobs": list_jobs(".", args.get("only", ""), int(args["most"]))}
    raise ValueError(f"unknown fs op: {op}")
