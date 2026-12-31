from __future__ import annotations

import struct

_ZIP_EOCD_SIG = b"PK\x05\x06"


_ZIP_MAX_EOCD_SPAN = 65_557


_ZIP_MAX_NUL_PADDING = 10_240


_ZIP_TAIL_SCAN_BYTES = 76_800


class ZipTailBuffer:
    """L-3: Rolling window over the last `_ZIP_TAIL_SCAN_BYTES` of a stream, used to spot appended/prefixed ZIPs."""

    __slots__ = ("_buf",)

    def __init__(self, initial: bytes = b"") -> None:
        self._buf = bytearray(initial[-_ZIP_TAIL_SCAN_BYTES:])

    def push(self, chunk: bytes) -> None:
        if len(chunk) >= _ZIP_TAIL_SCAN_BYTES:
            self._buf = bytearray(chunk[-_ZIP_TAIL_SCAN_BYTES:])
            return
        self._buf.extend(chunk)
        if len(self._buf) > _ZIP_TAIL_SCAN_BYTES:
            del self._buf[: len(self._buf) - _ZIP_TAIL_SCAN_BYTES]

    def has_eocd(self) -> bool:
        return _ZIP_EOCD_SIG in self._buf


def has_aligned_zip_eocd(data: bytes) -> bool:
    """L-3: True when ANY EOCD signature in the tail window ends (record + comment + all-NUL padding) exactly at EOF.

    `zipfile.is_zipfile` stops looking 65,557 bytes before EOF, so it misses a prefixed ZIP with a long comment and
    NUL padding. Checking every signature (not only the last) also stops a decoy signature inside the comment."""
    n = len(data)
    tail = data[max(0, n - _ZIP_TAIL_SCAN_BYTES) :]
    m = len(tail)
    content_end = len(tail.rstrip(b"\x00"))
    idx = tail.find(_ZIP_EOCD_SIG)
    while idx != -1 and idx + 22 <= m:
        end = idx + 22 + struct.unpack_from("<H", tail, idx + 20)[0]
        if content_end <= end <= m and m - end <= _ZIP_MAX_NUL_PADDING:
            return True
        idx = tail.find(_ZIP_EOCD_SIG, idx + 4)
    return False


def find_zip_eocd(data: bytes) -> tuple[int, int, int, int, int] | None:
    """H-4 / M-1 / M-5: Locate the ZIP End of Central Directory record BEFORE constructing `zipfile.ZipFile`.

    Requires the VERY LAST `PK\\x05\\x06` signature in the tail to be exact EOF-aligned (blocking comment-embedded
    second EOCDs), refuses ZIP64 locators when no EOCD sentinel is present (M-1: blocks ZIP64/EOCD directory split
    polyglots), and verifies every non-sentinel EOCD field agrees with the ZIP64 EOCD record.
    Returns `(eocd_pos, entries_total, cd_size, cd_offset, comment_len)` or `None`.
    """
    n = len(data)
    if n < 22:
        return None
    search_start = max(0, n - _ZIP_MAX_EOCD_SPAN - _ZIP_MAX_NUL_PADDING)
    idx = data.rfind(_ZIP_EOCD_SIG, search_start)
    if idx < 0 or idx + 22 > n:
        return None
    comment_len = struct.unpack_from("<H", data, idx + 20)[0]
    eocd_end = idx + 22 + comment_len
    if eocd_end > n:
        return None
    if eocd_end < n:
        trailing = data[eocd_end:]
        if len(trailing) > _ZIP_MAX_NUL_PADDING or trailing.strip(b"\x00"):
            return None
    disk, cd_disk, entries_disk, entries_total, cd_size, cd_offset = struct.unpack_from(
        "<HHHHII", data, idx + 4
    )
    has_sentinel = (
        disk == 0xFFFF
        or cd_disk == 0xFFFF
        or entries_disk == 0xFFFF
        or entries_total == 0xFFFF
        or cd_size == 0xFFFFFFFF
        or cd_offset == 0xFFFFFFFF
    )
    loc_pos = idx - 20
    has_z64_loc = loc_pos >= 0 and data[loc_pos : loc_pos + 4] == b"PK\x06\x07"
    if has_z64_loc:
        z64_disk, z64_off, total_disks = struct.unpack_from("<IQI", data, loc_pos + 4)
        if (
            z64_disk != 0
            or total_disks > 1
            or z64_off + 56 > loc_pos
            or data[z64_off : z64_off + 4] != b"PK\x06\x06"
        ):
            return None
        z64_rec_size = struct.unpack_from("<Q", data, z64_off + 4)[0]
        if z64_off + 12 + z64_rec_size != loc_pos:
            return None
        z64_disk_num, z64_cd_disk, z64_entries_disk, z64_entries_total, z64_cd_size, z64_cd_offset = (
            struct.unpack_from("<IIQQQQ", data, z64_off + 16)
        )
        if z64_disk_num != 0 or z64_cd_disk != 0 or z64_entries_disk != z64_entries_total:
            return None
        if disk != 0xFFFF and disk != z64_disk_num:
            return None
        if cd_disk != 0xFFFF and cd_disk != z64_cd_disk:
            return None
        if entries_disk != 0xFFFF and entries_disk != z64_entries_disk:
            return None
        if entries_total != 0xFFFF and entries_total != z64_entries_total:
            return None
        if cd_size != 0xFFFFFFFF and cd_size != z64_cd_size:
            return None
        if cd_offset != 0xFFFFFFFF and cd_offset != z64_cd_offset:
            return None
        if z64_off < z64_cd_offset + z64_cd_size:
            return None
        entries_total, cd_size, cd_offset = z64_entries_total, z64_cd_size, z64_cd_offset
    elif has_sentinel:
        return None
    return idx, entries_total, cd_size, cd_offset, comment_len
