from __future__ import annotations

import base64
import hashlib
import hmac
import json

SOCKET = "s"


MAX_REQUEST = 4_000_000


MAX_NONCES = 200_000


EXIT_NO_WORKER = 7


EXIT_ENDED = 9


EXIT_CUT = 10


KEEP_ENV = (
    "PATH",
    "HOME",
    "LANG",
    "LC_ALL",
    "TZ",
    "TMPDIR",
    "MPLBACKEND",
    "MPLCONFIGDIR",
    "PYTHONDONTWRITEBYTECODE",
    "HTTPS_PROXY",
    "HTTP_PROXY",
    "NO_PROXY",
)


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
