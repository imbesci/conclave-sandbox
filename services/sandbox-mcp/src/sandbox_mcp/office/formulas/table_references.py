from __future__ import annotations

import re

_STRUCT_REF_EXT_RE = re.compile(r"https?://|ftp://|file:|\\\\|//|\||[A-Za-z]:[\\/]", re.IGNORECASE)
_AFTER_STRUCT_BANG_RE = re.compile(r"^\s*[^+\-*/&,)=<>^;{}\s\[\]]+!")


def _scan_struct_ref(body: str, start: int, *, allow_empty: bool = False) -> int | None:
    """Scan a balanced Excel structured table reference `[...]` (max depth 2, honoring `'` escapes)
    while rejecting external workbook refs (`[book.xlsx]Sheet1!A1`), URLs, UNC paths, and pipes."""
    if body[start : start + 1] != "[":
        return None
    at = start + 1
    depth = 1
    inner = ""
    while at < len(body) and depth > 0:
        char = body[at]
        if char == "'" and body[at + 1 : at + 2] in ("'", "[", "]", "#", "@"):
            inner += body[at + 1]
            at += 2
            continue
        if char == "[":
            depth += 1
        elif char == "]":
            depth -= 1
        if depth > 2 or char in ("\n", "\r", "|"):
            return None
        if depth > 0:
            inner += char
        at += 1
    if depth != 0 or _STRUCT_REF_EXT_RE.search(inner) or not (inner or allow_empty):
        return None
    return None if _AFTER_STRUCT_BANG_RE.match(body[at:]) else at
