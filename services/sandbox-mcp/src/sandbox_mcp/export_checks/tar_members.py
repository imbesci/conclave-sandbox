from __future__ import annotations

import tarfile
import threading
from typing import Any

from sandbox_mcp.export_checks.cancelling import _check_server_abort
from sandbox_mcp.export_checks.xml_text import _scan_export_normalized


def _read_bounded_single_copy(
    head: bytes,
    stream: Any,
    *,
    cap: int,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> bytes | None:
    """M-3: Read `head` + `stream` into ONE bytearray (never allocating both `rest` and `head + rest`)."""
    if len(head) > cap:
        return None
    buf = bytearray(head)
    while True:
        _check_server_abort(deadline, cancel_event)
        rem = cap - len(buf)
        chunk = stream.read(min(262_144, rem + 1))
        if not chunk:
            break
        if len(buf) + len(chunk) > cap:
            return None
        buf.extend(chunk)
    return bytes(buf)


def _validate_tar_member_and_meta(
    member: tarfile.TarInfo,
    meta_bytes: bytes | None,
    *,
    prefix: str,
    dlp_extra_regex: str | None = None,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
) -> str | None:
    """H-1: Enforce strict tar member-type allowlist (regular files & directories ONLY, NO PAX-sparse members!),
    cap PAX/longname metadata, reject hidden ZIP payloads in tar metadata/padding, and run DLP on metadata."""
    if member.type in (tarfile.SYMTYPE, tarfile.LNKTYPE):
        return f"{prefix}: archive contains unsupported link member"
    if member.type not in (tarfile.REGTYPE, tarfile.AREGTYPE, tarfile.DIRTYPE):
        return f"{prefix}: archive contains unsupported tar member type"
    if member.sparse is not None or any(
        str(k).upper().startswith("GNU.SPARSE") for k in (member.pax_headers or ())
    ):
        return f"{prefix}: archive contains unsupported sparse tar member"
    if len(member.name) > 4_096 or "\x00" in member.name:
        return f"{prefix}: archive contains unsafe tar member name"
    pax_size = sum(len(str(k)) + len(str(v)) for k, v in (member.pax_headers or {}).items())
    if pax_size > 65_536:
        return f"{prefix}: archive contains oversized PAX metadata"
    if meta_bytes is None:
        return f"{prefix}: archive contains oversized tar metadata or padding"
    if b"PK\x05\x06" in meta_bytes or b"PK\x03\x04" in meta_bytes:
        return f"{prefix}: archive contains hidden ZIP payload in tar metadata"
    if dlp_extra_regex is not None:
        blocked = _scan_export_normalized(
            meta_bytes, extra_regex=dlp_extra_regex, deadline=deadline, cancel_event=cancel_event
        )
        if blocked:
            return blocked
        meta_txt = "\n".join(
            [
                member.name,
                member.uname or "",
                member.gname or "",
                member.linkname or "",
                *(f"{k}={v}" for k, v in (member.pax_headers or {}).items()),
            ]
        )
        blocked2 = _scan_export_normalized(
            meta_txt.encode("utf-8", errors="ignore"),
            extra_regex=dlp_extra_regex,
            deadline=deadline,
            cancel_event=cancel_event,
        )
        if blocked2:
            return blocked2
    return None
