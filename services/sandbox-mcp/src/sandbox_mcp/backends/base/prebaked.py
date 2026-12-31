from __future__ import annotations

import functools
import hashlib
import os
from typing import Any

from sandbox_mcp.shipped_source import shipped_source

_PREBAKED_MISMATCH_EXIT = 77


_PREBAKED_LATCH_MAX = 512


_FS_PREBAKED_BOOTSTRAP = (
    "import hashlib,json,os,stat,sys\n"
    "d,want,n,op=sys.argv[1],sys.argv[2],int(sys.argv[3]),sys.argv[4]\n"
    "try:\n"
    " dst=os.lstat(d)\n"
    "except OSError:\n"
    " sys.exit(77)\n"
    "if not stat.S_ISDIR(dst.st_mode) or dst.st_uid!=0 or (dst.st_mode&0o022):sys.exit(77)\n"
    "fp=os.path.join(d,'fs_ops.py')\n"
    "try:\n"
    " fd=os.open(fp,os.O_RDONLY|getattr(os,'O_NOFOLLOW',0))\n"
    "except OSError:\n"
    " sys.exit(77)\n"
    "try:\n"
    " fst=os.fstat(fd)\n"
    " if not stat.S_ISREG(fst.st_mode) or fst.st_uid!=0 or (fst.st_mode&0o022):sys.exit(77)\n"
    " with os.fdopen(fd,'rb') as fh:\n"
    "  raw=fh.read()\n"
    "except OSError:\n"
    " sys.exit(77)\n"
    "if hashlib.sha256(raw).hexdigest()!=want:sys.exit(77)\n"
    "ns={'__name__':'fs_ops'}\n"
    "exec(compile(raw,'fs_ops.py','exec'),ns)\n"
    "c=[];g=0\n"
    "while g<n:\n"
    " p=sys.stdin.buffer.read(n-g)\n"
    " if not p:break\n"
    " c.append(p);g+=len(p)\n"
    "try:\n"
    " res=ns['dispatch_remote'](op,json.loads(b''.join(c)))\n"
    " sys.stdout.write(json.dumps(res))\n"
    "except ns['FsPathError'] as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(4)\n"
    "except FileNotFoundError as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(2)\n"
    "except ValueError as e:\n"
    " sys.stderr.write(str(e)+'\\n');sys.exit(3)\n"
    "except Exception as e:\n"
    " sys.stderr.write(type(e).__name__+': '+str(e)+'\\n');sys.exit(1)\n"
)


def _prebaked_dir() -> str:
    return os.environ.get("CONCLAVE_SANDBOX_PREBAKED_DIR", "").strip()


def _sandbox_latch_key(handle: dict[str, Any]) -> str:
    for k in ("pod", "claim", "container", "id", "work"):
        v = handle.get(k)
        if v:
            return f"{k}:{v}"
    return ""


def _set_bounded_latch(
    store: dict[str, bool], key: str, value: bool, *, limit: int = _PREBAKED_LATCH_MAX
) -> None:
    if not key:
        return
    if key not in store and len(store) >= limit:
        store.pop(next(iter(store)), None)
    store[key] = value


@functools.lru_cache(maxsize=1)
def _fs_ops_source() -> tuple[str, int, str]:
    raw = shipped_source("sandbox_mcp.backends.fs_ops").encode("utf-8")
    return raw.decode("utf-8"), len(raw), hashlib.sha256(raw).hexdigest()
