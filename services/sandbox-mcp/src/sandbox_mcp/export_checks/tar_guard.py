from __future__ import annotations

from sandbox_mcp.export_checks.tar_headers import (
    BLOCK,
    PAX_TYPES,
    TarHeaderRules,
    _TarHeaderGuardAbort,
    padded_size,
)


class TarGuard:
    """Checks the headers of a tar that arrives in chunks, before `tarfile` reads them.

    It collects one header, or the records after a PAX header, and skips the data of the members.
    """

    def __init__(self, *, max_entries: int, max_entry_bytes: int, strict_polyglot: bool = True) -> None:
        self._rules = TarHeaderRules(max_entries=max_entries, max_entry_bytes=max_entry_bytes)
        self._strict = strict_polyglot
        self._collected = bytearray()
        self._wanted = BLOCK
        self._pax_type: bytes | None = None
        self._to_skip = 0
        self._has_ended = False

    def check(self, chunk: bytes) -> None:
        at = 0
        while at < len(chunk):
            if self._has_ended:
                if self._strict and chunk[at:].lstrip(b"\x00"):
                    raise _TarHeaderGuardAbort("trailing data after tar archive")
                return
            if self._to_skip:
                skipped = min(len(chunk) - at, self._to_skip)
                self._to_skip -= skipped
                at += skipped
                continue
            part = chunk[at : at + self._wanted - len(self._collected)]
            self._collected += part
            at += len(part)
            if len(self._collected) == self._wanted:
                self._read_collected()

    def _read_collected(self) -> None:
        collected = bytes(self._collected)
        self._collected.clear()
        if self._pax_type is not None:
            self._rules.read_pax_records(self._pax_type, collected)
            self._pax_type = None
            self._to_skip = padded_size(len(collected)) - len(collected)
            self._wanted = BLOCK
        elif not any(collected):
            self._has_ended = True
        else:
            self._read_header(collected)

    def _read_header(self, header: bytes) -> None:
        member_type, size = self._rules.read_header(header)
        if member_type in PAX_TYPES and size > 0:
            self._pax_type = member_type
            self._wanted = size
        else:
            self._to_skip = padded_size(size)
