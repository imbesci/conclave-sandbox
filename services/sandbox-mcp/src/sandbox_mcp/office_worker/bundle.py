from __future__ import annotations

import base64
import functools
import hashlib
import io
import zipfile
from pathlib import Path

from sandbox_mcp.office_worker.limits import _OFFICE_MODULES


@functools.lru_cache(maxsize=1)
def _runtime_bundle_hash() -> str:
    """Deterministic SHA-256 of all Office runtime modules, used to validate pre-baked executor bytecode."""
    from sandbox_mcp.shipped_source import shipped_source

    h = hashlib.sha256()
    for fname in sorted(_OFFICE_MODULES):
        raw = shipped_source(f"sandbox_mcp.{Path(fname).stem}").encode("utf-8")
        h.update(fname.encode("utf-8") + b"\0" + str(len(raw)).encode("ascii") + b"\0" + raw)
    return h.hexdigest()


@functools.lru_cache(maxsize=1)
def _runtime_bundle_b64() -> str:
    """Package `pptx_icons.py`, `pptx_templates.py`, `pptx_builder.py`, `sandbox_helpers.py`, `office.py`, and
    `office_worker.py` in memory for zero-disk execution inside executor sandboxes."""
    from sandbox_mcp.shipped_source import shipped_source

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for fname in _OFFICE_MODULES:
            zf.writestr(fname, shipped_source(f"sandbox_mcp.{Path(fname).stem}"))
    return base64.b64encode(buf.getvalue()).decode("ascii")


_EXECUTOR_PREBAKED_BOOTSTRAP = (
    "import hashlib,json,os,stat,sys,types\n"
    "d,want,n=sys.argv[1],sys.argv[2],int(sys.argv[3])\n"
    "pkg_d=os.path.join(d,'sandbox_mcp')\n"
    "for p in (d,pkg_d):\n"
    " try:\n"
    "  st=os.lstat(p)\n"
    " except OSError:\n"
    "  sys.exit(77)\n"
    " if not stat.S_ISDIR(st.st_mode) or st.st_uid!=0 or (st.st_mode&0o022):sys.exit(77)\n"
    "order=('pptx_icons.py','pptx_templates.py','pptx_builder.py','pptx_qa.py','pptx_render.py','sandbox_helpers.py','office.py','office_worker.py')\n"
    "mods={}\n"
    "for fn in order:\n"
    " try:\n"
    "  fd=os.open(os.path.join(pkg_d,fn),os.O_RDONLY|getattr(os,'O_NOFOLLOW',0))\n"
    " except OSError:\n"
    "  sys.exit(77)\n"
    " try:\n"
    "  fst=os.fstat(fd)\n"
    "  if not stat.S_ISREG(fst.st_mode) or fst.st_uid!=0 or (fst.st_mode&0o022):sys.exit(77)\n"
    "  with os.fdopen(fd,'rb') as fh:\n"
    "   mods[fn]=fh.read()\n"
    " except OSError:\n"
    "  sys.exit(77)\n"
    "h=hashlib.sha256()\n"
    "for fn in sorted(mods):\n"
    " raw=mods[fn]\n"
    " h.update(fn.encode('utf-8')+b'\\x00'+str(len(raw)).encode('ascii')+b'\\x00'+raw)\n"
    "if h.hexdigest()!=want:sys.exit(77)\n"
    "pkg=types.ModuleType('sandbox_mcp');pkg.__path__=[];sys.modules['sandbox_mcp']=pkg\n"
    "for fn in order:\n"
    " mname='sandbox_mcp.'+fn[:-3]\n"
    " m=types.ModuleType(mname);m.__package__='sandbox_mcp';sys.modules[mname]=m\n"
    " exec(compile(mods[fn],fn,'exec'),m.__dict__)\n"
    "m_wrk=sys.modules['sandbox_mcp.office_worker']\n"
    "chunks=[];got_n=0\n"
    "while got_n<n:\n"
    " p=sys.stdin.buffer.read(n-got_n)\n"
    " if not p:break\n"
    " chunks.append(p);got_n+=len(p)\n"
    "req=json.loads(b''.join(chunks).decode('utf-8'))\n"
    "m_wrk._apply_resource_limits()\n"
    "res=m_wrk._run_request_safe(req)\n"
    "sys.stdout.write(json.dumps(res, default=str)); sys.stdout.flush()"
)
