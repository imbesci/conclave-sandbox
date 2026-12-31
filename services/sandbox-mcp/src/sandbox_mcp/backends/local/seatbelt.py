"""Local development backend: a folder per sandbox and a subprocess per command.

It exists to run the stack and the tests on a laptop with the same rules as a real sandbox. On macOS a seatbelt profile
keeps session code to its own folder: no network, no other sandbox, no home folder, no signals to anything outside. On
Linux a user namespace drops the network and, where the system allows it, a mount namespace hides the other sandboxes.
CPU time, memory and file size are capped and the environment starts empty.

It shares the machine's kernel and user, so use the Docker or Kubernetes backend for anything shared.
"""

from __future__ import annotations

import functools
import logging
import os
import shutil
import sys

log = logging.getLogger("conclave.sandbox.local")


SANDBOX_EXEC = "/usr/bin/sandbox-exec"


SEATBELT = """
(version 1)
(allow default)
(deny network*)
(deny file-write*)
(allow file-write* (subpath (param "WORK")) (literal "/dev/null") (literal "/dev/zero") (literal "/dev/tty") (subpath "/dev/fd"))
(deny file-write* (literal (param "WS_MARK")))
(deny file-write-unlink file-write-mode (literal (param "CONCLAVE_DIR")))
(deny file-read-data (subpath "/Users") (subpath "/Volumes") (subpath "/private/tmp") (subpath "/private/var/tmp") (subpath "/private/var/folders") (subpath "/Library/Keychains"))
(deny file-read* file-read-data file-read-metadata (subpath (param "ROOT")))
(allow file-read* file-read-data file-read-metadata (subpath (param "WORK")))
(deny file-read* file-read-data (literal (param "WS_MARK")))
(deny file-read-xattr (literal (param "RUNNER_MARK")))
(allow file-read-data (subpath (param "VENV")) (subpath (param "BASE")) (vnode-type SYMLINK))
(deny signal)
(allow signal (target same-sandbox))
(deny process-info*)
(allow process-info* (target same-sandbox))
(deny mach-lookup (global-name "com.apple.pasteboard.1") (global-name "com.apple.SecurityServer") (global-name "com.apple.securityd.xpc"))
(deny appleevent-send)
""".strip()


HIDE_OTHERS = """
import ctypes, os, sys
root, work = sys.argv[1:3]
libc = ctypes.CDLL(None, use_errno=True)
def mount(src, dst, kind, flags, data=None):
    enc = lambda v: v and v.encode()
    if libc.mount(enc(src), enc(dst), enc(kind), ctypes.c_ulong(flags), enc(data)):
        raise OSError(ctypes.get_errno(), "mount " + dst)
fd = os.open(work, os.O_PATH | os.O_DIRECTORY)
mount("none", "/", None, 16384 | 262144)
mount("none", root, "tmpfs", 0, "mode=755,size=1m")
os.makedirs(work)
mount(f"/proc/self/fd/{fd}", work, None, 4096)
mount("none", root, None, 32 | 1)
os.close(fd)
os.chdir(work)
for cap in range(64):
    libc.prctl(24, cap, 0, 0, 0)
libc.prctl(38, 1, 0, 0, 0)
os.execvp(sys.argv[3], sys.argv[3:])
""".strip()


class Confinement:
    @functools.cached_property
    def confinement(self) -> str:
        """``seatbelt``, ``mounts`` (Linux, other sandboxes hidden), ``network`` (Linux, network only) or ``none``."""
        if not self.isolate_net:
            return "none"
        if sys.platform == "darwin":
            return "seatbelt" if os.access(SANDBOX_EXEC, os.X_OK) else "none"
        if not shutil.which("unshare"):
            return "none"
        for kind in ("mounts", "network"):
            if self._works(kind):
                return kind
        log.warning("no user namespaces here: local sandboxes are not cut off from the network")
        return "none"
