from __future__ import annotations

import base64
import json
import os
import re

_CREDENTIAL_PATTERNS = [
    re.compile(rb"(?:AKIA|ASIA)[0-9A-Z]{16}"),
    re.compile(rb"-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----"),
]


_JWT_CAND_RE = re.compile(
    rb"(?<![A-Za-z0-9_-])([A-Za-z0-9_-]++)(?=\.eyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{12,})"
)


def _looks_like_jwt_header(head: bytes) -> bool:
    if len(head) < 11 or len(head) > 4096:
        return False
    try:
        padded = head + b"=" * (-len(head) % 4)
        obj = json.loads(base64.urlsafe_b64decode(padded))
        return isinstance(obj, dict) and "alg" in obj
    except Exception:
        return False


def _has_jwt_bytes(data: bytes) -> bool:
    if b"eyJ" not in data:
        return False
    for m in _JWT_CAND_RE.finditer(data):
        seg = m[1][-4096:]
        pos = 0
        while True:
            idx = seg.find(b"eyJ", pos)
            if idx == -1 or len(seg) - idx < 11:
                break
            if _looks_like_jwt_header(seg[idx:]):
                return True
            pos = idx + 3
    return False


def _scan_export(data: bytes, *, extra_regex: str = "") -> str | None:
    """Block credential-like material (and env/platform configured deny regex) from leaving a sandbox."""
    for pat in _CREDENTIAL_PATTERNS:
        if pat.search(data):
            return "export refused: content looks like a credential"
    if _has_jwt_bytes(data):
        return "export refused: content looks like a credential"
    for extra in (os.environ.get("CONCLAVE_EXPORT_DENY_REGEX", "").strip(), extra_regex.strip()):
        if not extra:
            continue
        try:
            if re.search(extra.encode(), data, re.IGNORECASE):
                return "export refused: content matched blocked export policy"
        except re.error:
            return "export refused: invalid platform export deny policy"
    return None
