from __future__ import annotations

import io
import posixpath
import struct
import threading
import zipfile

from sandbox_mcp.office.audit.streams import _check_audit_abort
from sandbox_mcp.office.limits import (
    MAX_ARCHIVE_ENTRIES,
    MAX_ARCHIVE_ENTRY_BYTES,
    MAX_ARCHIVE_RATIO,
    MAX_ARCHIVE_TOTAL_BYTES,
    MAX_OFFICE_INPUT_BYTES,
)
from sandbox_mcp.office.zip_files.end_record import _ZIP_MAX_NUL_PADDING, find_zip_eocd


def validate_zip_pre_open(data: bytes, *, max_entries: int) -> tuple[int, int, int, int, int]:
    """H-4: Bound and walk the raw ZIP Central Directory BEFORE `zipfile.ZipFile` allocates any `ZipInfo` objects.

    Rejects understated EOCD counts (e.g. EOCD claiming 1 entry over 430k real CD records) and unaligned trailing EOCDs.
    Handles prefixed ZIPs cleanly so DLP scans still report `"credential"` before `validate_zip_strict_layout` refuses them.
    """
    eocd = find_zip_eocd(data)
    if eocd is None:
        raise ValueError("corrupt or unreadable ZIP archive (missing EOF-aligned EOCD)")
    eocd_pos, entries_total, cd_size, cd_offset, _comment_len = eocd
    if entries_total > max_entries:
        raise ValueError("Office archive exceeds maximum entry count")
    if cd_size > max(20_000_000, max_entries * 2_048):
        raise ValueError("Office archive central directory exceeds size limit")
    cd_end = eocd_pos
    loc_pos = eocd_pos - 20
    if loc_pos >= 0 and data[loc_pos : loc_pos + 4] == b"PK\x06\x07":
        z64_off = struct.unpack_from("<Q", data, loc_pos + 8)[0]
        if z64_off + 56 <= loc_pos and data[z64_off : z64_off + 4] == b"PK\x06\x06":
            cd_end = z64_off
    actual_cd_start = cd_end - cd_size
    if actual_cd_start < 0 or cd_offset < 0 or actual_cd_start < cd_offset:
        raise ValueError("corrupt ZIP central directory bounds")
    pos = actual_cd_start
    actual = 0
    while pos < cd_end:
        if pos + 46 > cd_end or data[pos : pos + 4] != b"PK\x01\x02":
            raise ValueError("corrupt ZIP central directory record")
        actual += 1
        if actual > max_entries:
            raise ValueError("Office archive exceeds maximum entry count")
        fn_len, ex_len, cm_len = struct.unpack_from("<HHH", data, pos + 28)
        pos += 46 + fn_len + ex_len + cm_len
    if pos != cd_end or actual != entries_total:
        raise ValueError("corrupt ZIP central directory entry count")
    return eocd


def zip_entry_data_slice(data: bytes, info: zipfile.ZipInfo) -> memoryview:
    """M-2: Return a zero-copy `memoryview` of `info`'s exact raw compressed payload bytes after verifying its LFH."""
    off = info.header_offset
    if off < 0 or off + 30 > len(data) or data[off : off + 4] != b"PK\x03\x04":
        raise ValueError("corrupt ZIP local file header")
    lfh_flags = struct.unpack_from("<H", data, off + 6)[0]
    lfh_comp_type = struct.unpack_from("<H", data, off + 8)[0]
    lfh_crc, lfh_csize, lfh_usize, lfh_fn_len, lfh_ex_len = struct.unpack_from("<IIIHH", data, off + 14)
    if (info.flag_bits | lfh_flags) & 0x61:
        raise ValueError("unsupported or encrypted ZIP entry")
    if lfh_comp_type != info.compress_type:
        raise ValueError("ambiguous ZIP layout: local/central compression method mismatch")
    if not (lfh_flags & 0x08):
        if lfh_csize != 0xFFFFFFFF and lfh_csize != info.compress_size:
            raise ValueError("ambiguous ZIP layout: local/central compressed size mismatch")
        if lfh_usize != 0xFFFFFFFF and lfh_usize != info.file_size:
            raise ValueError("ambiguous ZIP layout: local/central uncompressed size mismatch")
        if lfh_crc != info.CRC:
            raise ValueError("ambiguous ZIP layout: local/central CRC mismatch")
    fn_end = off + 30 + lfh_fn_len
    start = fn_end + lfh_ex_len
    end = start + info.compress_size
    if fn_end > len(data) or end > len(data):
        raise ValueError("corrupt ZIP entry bounds")
    try:
        lfh_name = data[off + 30 : fn_end].decode("utf-8" if (lfh_flags & 0x800) else "cp437")
    except UnicodeDecodeError as exc:
        raise ValueError("corrupt ZIP local filename encoding") from exc
    if lfh_name != info.orig_filename:
        raise ValueError("ambiguous ZIP layout: local/central filename mismatch")
    return memoryview(data)[start:end]


def iter_verified_zip_chunks(
    data: bytes,
    info: zipfile.ZipInfo,
    *,
    chunk_size: int = 262_144,
    max_entry_bytes: int,
    max_total_remaining: int,
    deadline: float | None = None,
    cancel_event: threading.Event | None = None,
):
    """M-2: Stream-decompress a `ZIP_STORED` or `ZIP_DEFLATED` entry directly from `data` without trusting
    `info.file_size` to truncate the DEFLATE stream! Yields every actual decompressed chunk and raises `ValueError`
    if actual uncompressed length != `info.file_size`, CRC mismatches, or trailing bytes follow DEFLATE EOF."""
    import zlib

    raw_mv = zip_entry_data_slice(data, info)
    cap = min(max_entry_bytes, max_total_remaining)
    if info.compress_type == zipfile.ZIP_STORED:
        if info.file_size != info.compress_size:
            raise ValueError("ambiguous ZIP layout: stored entry size mismatch")
        if len(raw_mv) > cap:
            raise ValueError("deliverable exceeds decompressed size limit")
        crc = 0
        pos = 0
        n = len(raw_mv)
        while pos < n:
            _check_audit_abort(deadline, cancel_event)
            piece = bytes(raw_mv[pos : pos + chunk_size])
            pos += len(piece)
            crc = zlib.crc32(piece, crc)
            yield piece
        if (crc & 0xFFFFFFFF) != info.CRC:
            raise ValueError("corrupt ZIP entry CRC")
        return
    if info.compress_type != zipfile.ZIP_DEFLATED:
        raise ValueError(f"unsupported ZIP compression method ({info.compress_type})")
    n = len(raw_mv)
    if n == 0:
        if info.file_size == 0 and info.CRC == 0:
            return
        raise ValueError("truncated ZIP deflate stream")
    dec = zlib.decompressobj(-zlib.MAX_WBITS)
    crc = 0
    total_out = 0
    pos = 0
    try:
        while not dec.eof:
            _check_audit_abort(deadline, cancel_event)
            room = cap - total_out + 1
            if room <= 0:
                raise ValueError("deliverable exceeds decompressed size limit")
            step = min(chunk_size, room)
            if dec.unconsumed_tail:
                out = dec.decompress(dec.unconsumed_tail, step)
            elif pos < n:
                inp = bytes(raw_mv[pos : pos + 65_536])
                pos += len(inp)
                out = dec.decompress(inp, step)
            else:
                out = dec.decompress(b"", step)
                if not out and not dec.eof:
                    out = dec.flush(step)
                if not out and not dec.eof:
                    raise ValueError("truncated ZIP deflate stream")
            if out:
                total_out += len(out)
                if total_out > cap:
                    raise ValueError("deliverable exceeds decompressed size limit")
                crc = zlib.crc32(out, crc)
                yield out
        tail_out = dec.flush()
    except zlib.error as exc:
        raise ValueError("corrupt ZIP deflate stream") from exc
    if tail_out:
        total_out += len(tail_out)
        if total_out > cap:
            raise ValueError("deliverable exceeds decompressed size limit")
        crc = zlib.crc32(tail_out, crc)
        yield tail_out
    if dec.unused_data or pos < n:
        raise ValueError("ambiguous ZIP layout: trailing bytes inside compressed entry")
    if total_out != info.file_size:
        raise ValueError("ambiguous ZIP layout: declared file_size does not match decompressed stream")
    if (crc & 0xFFFFFFFF) != info.CRC:
        raise ValueError("corrupt ZIP entry CRC")


def validate_zip_strict_layout(
    data: bytes,
    infos: list[zipfile.ZipInfo],
    *,
    eocd: tuple[int, int, int, int, int],
) -> None:
    """M-5: Reject ambiguous/polyglot ZIP layouts (prepended ZIPs like `creds.zip + clean.zip`, comment-embedded
    ZIPs where `ditto` and Python disagree, unreferenced gaps/entries missing from the central directory, or trailing data)."""
    eocd_pos, _entries_total, cd_size, cd_offset, comment_len = eocd
    eocd_end = eocd_pos + 22 + comment_len
    if eocd_end > len(data):
        raise ValueError("ambiguous ZIP layout: truncated EOCD comment")
    if eocd_end < len(data):
        trailing = data[eocd_end:]
        if len(trailing) > _ZIP_MAX_NUL_PADDING or trailing.strip(b"\x00"):
            raise ValueError("ambiguous ZIP layout: trailing bytes after EOCD")
    comment_bytes = data[eocd_pos + 22 : eocd_end]
    if b"PK\x05\x06" in comment_bytes or b"PK\x03\x04" in comment_bytes:
        raise ValueError("ambiguous ZIP layout: ZIP signatures inside archive comment")
    if not infos:
        if cd_offset != 0 or cd_size != 0 or eocd_pos != 0:
            raise ValueError("ambiguous ZIP layout: unreferenced bytes in empty archive")
        return
    ordered = sorted(infos, key=lambda inf: inf.header_offset)
    if ordered[0].header_offset != 0 or data[:4] != b"PK\x03\x04":
        raise ValueError("ambiguous ZIP layout: archive does not start at offset 0")
    cursor = 0
    n_infos = len(ordered)
    for idx, info in enumerate(ordered):
        if info.header_offset != cursor:
            raise ValueError("ambiguous ZIP layout: unreferenced gap or missing central-directory entry")
        if cursor + 30 > len(data) or data[cursor : cursor + 4] != b"PK\x03\x04":
            raise ValueError("corrupt ZIP local file header")
        lfh_flags = struct.unpack_from("<H", data, cursor + 6)[0]
        lfh_fname_len, lfh_extra_len = struct.unpack_from("<HH", data, cursor + 26)
        data_end = cursor + 30 + lfh_fname_len + lfh_extra_len + info.compress_size
        next_expected = ordered[idx + 1].header_offset if (idx + 1) < n_infos else cd_offset
        if lfh_flags & 0x08:
            dd_gap = next_expected - data_end
            if data[data_end : data_end + 4] == b"PK\x07\x08":
                if dd_gap not in (16, 24):
                    raise ValueError("ambiguous ZIP layout: unexpected gap after data descriptor")
            elif dd_gap not in (12, 20):
                raise ValueError("ambiguous ZIP layout: unexpected gap after data descriptor")
            cursor = next_expected
        else:
            cursor = data_end
    if cursor != cd_offset:
        raise ValueError("ambiguous ZIP layout: unreferenced bytes before central directory")
    cd_end = cd_offset + cd_size
    if cd_end > eocd_pos:
        raise ValueError("corrupt ZIP central directory bounds")
    if cd_end < eocd_pos:
        loc_pos = eocd_pos - 20
        if not (
            loc_pos >= cd_end
            and data[cd_end : cd_end + 4] == b"PK\x06\x06"
            and data[loc_pos : loc_pos + 4] == b"PK\x06\x07"
            and struct.unpack_from("<Q", data, loc_pos + 8)[0] == cd_end
        ):
            raise ValueError("ambiguous ZIP layout: unreferenced bytes between central directory and EOCD")


def validate_office_input_bounds(
    data: bytes,
    *,
    max_input_bytes: int = MAX_OFFICE_INPUT_BYTES,
    max_entries: int = MAX_ARCHIVE_ENTRIES,
    max_entry_bytes: int = MAX_ARCHIVE_ENTRY_BYTES,
    max_total_bytes: int = MAX_ARCHIVE_TOTAL_BYTES,
    max_ratio: int = MAX_ARCHIVE_RATIO,
) -> None:
    """Enforce strict byte-size and ZIP archive bounds BEFORE passing untrusted bytes to any parser (H1, H4, H5, M5, M8, N3)."""
    if not data:
        raise ValueError("empty Office file")
    if len(data) > max_input_bytes:
        raise ValueError(f"Office file exceeds maximum input size ({max_input_bytes} bytes)")
    is_zip = data[:4] == b"PK\x03\x04" or zipfile.is_zipfile(io.BytesIO(data))
    if not is_zip:
        return
    if data[:4] != b"PK\x03\x04":
        raise ValueError("corrupt or unreadable OOXML archive")
    eocd = validate_zip_pre_open(data, max_entries=max_entries)
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            infos = zf.infolist()
            if len(infos) > max_entries:
                raise ValueError("Office archive exceeds maximum entry count")
            validate_zip_strict_layout(data, infos, eocd=eocd)
            total = 0
            for info in infos:
                if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                    raise ValueError(f"unsupported ZIP compression method: {info.compress_type}")
                norm = posixpath.normpath(info.filename)
                if info.filename.startswith("/") or norm == ".." or norm.startswith("../"):
                    raise ValueError("Office archive contains unsafe path")
                if info.file_size > max_entry_bytes:
                    raise ValueError("Office archive entry exceeds size limit")
                if (
                    info.file_size > 1_000_000
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > max_ratio
                ):
                    raise ValueError("Office archive exceeds compression ratio limit")
                total += info.file_size
                if total > max_total_bytes:
                    raise ValueError("Office archive exceeds total decompressed size limit")
    except zipfile.BadZipFile as exc:
        raise ValueError("corrupt or unreadable OOXML archive") from exc
