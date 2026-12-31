from __future__ import annotations

import bz2
import lzma
import threading
import zlib
from typing import Any, Literal

from sandbox_mcp.export_checks.cancelling import _check_server_abort


class _BoundedDecompressStream:
    """Streaming gzip/bz2/xz decompressor enforcing `max_bytes`, `max_ratio`, concatenated streams, and
    rejecting (or exposing for DLP when `strict_polyglot=False`, L-4) trailing polyglot bytes (H-1, M-3)."""

    def __init__(
        self,
        data: bytes,
        kind: Literal["gzip", "bz2", "xz"],
        *,
        max_bytes: int,
        max_ratio: int,
        deadline: float | None = None,
        cancel_event: threading.Event | None = None,
        strict_polyglot: bool = True,
    ) -> None:
        self._data = data
        self._kind = kind
        self._max_bytes = max_bytes
        self._max_ratio = max_ratio
        self._deadline = deadline
        self._cancel = cancel_event
        self._strict_polyglot = strict_polyglot
        self._pos = 0
        self._pending = b""
        self._dec: Any = None
        self._out_buf = bytearray()
        self.total_out = 0
        self.eof = False
        self.trailing_offset: int | None = None
        self._open_next()

    def _new_dec(self) -> Any:
        if self._kind == "gzip":
            return zlib.decompressobj(16 + zlib.MAX_WBITS)
        if self._kind == "bz2":
            return bz2.BZ2Decompressor()
        return lzma.LZMADecompressor()

    def _next_input_bytes(self) -> bytes:
        if self._pending:
            out = self._pending
            self._pending = b""
            return out
        if self._pos >= len(self._data):
            return b""
        chunk = self._data[self._pos : self._pos + 65_536]
        self._pos += len(chunk)
        return chunk

    def _open_next(self) -> None:
        while True:
            if not self._pending:
                if self._pos >= len(self._data):
                    self.eof = True
                    self._dec = None
                    return
                self._pending = self._data[self._pos : self._pos + 65_536]
                self._pos += len(self._pending)
            stripped = self._pending.lstrip(b"\x00")
            if stripped:
                self._pending = stripped
                break
            self._pending = b""
        magic = _STREAM_MAGIC[self._kind]
        while len(self._pending) < len(magic) and self._pos < len(self._data):
            nxt = self._data[self._pos : self._pos + 65_536]
            self._pos += len(nxt)
            self._pending += nxt
        if not self._pending.startswith(magic):
            if self._strict_polyglot:
                raise ValueError("trailing data after compressed stream")
            self.trailing_offset = max(0, self._pos - len(self._pending))
            self.eof = True
            self._dec = None
            return
        self._dec = self._new_dec()

    def _pump(self, want: int) -> None:
        while not self.eof and len(self._out_buf) < want:
            _check_server_abort(self._deadline, self._cancel)
            if self._dec is None:
                self._open_next()
                if self.eof:
                    break
            room = self._max_bytes - self.total_out + 1
            step = min(max(want - len(self._out_buf), 65_536), room)
            try:
                if self._kind == "gzip":
                    if self._dec.unconsumed_tail:
                        produced = self._dec.decompress(self._dec.unconsumed_tail, step)
                    else:
                        inp = self._next_input_bytes()
                        if not inp:
                            if not self._dec.eof:
                                raise ValueError("truncated compressed stream")
                            produced = b""
                        else:
                            produced = self._dec.decompress(inp, step)
                elif self._kind == "bz2":
                    if self._dec.needs_input:
                        inp = self._next_input_bytes()
                        if not inp:
                            raise ValueError("truncated compressed stream")
                        produced = self._dec.decompress(inp, max_length=step)
                    else:
                        produced = self._dec.decompress(b"", max_length=step)
                else:
                    if self._dec.needs_input:
                        inp = self._next_input_bytes()
                        if not inp:
                            raise ValueError("truncated compressed stream")
                        produced = self._dec.decompress(inp, max_length=step)
                    else:
                        produced = self._dec.decompress(b"", max_length=step)
            except (zlib.error, OSError, EOFError, lzma.LZMAError) as exc:
                raise ValueError("corrupt compressed stream") from exc

            if produced:
                self.total_out += len(produced)
                if self.total_out > self._max_bytes:
                    raise ValueError("deliverable exceeds decompressed size limit")
                if (
                    self.total_out > 1_000_000
                    and len(self._data) > 0
                    and (self.total_out / len(self._data)) > self._max_ratio
                ):
                    raise ValueError("deliverable archive exceeds compression ratio limit")
                self._out_buf.extend(produced)

            if self._dec.eof:
                unused = self._dec.unused_data
                self._pending = unused + self._pending
                self._dec = None
                self._open_next()

    def read(self, size: int = -1) -> bytes:
        if size is None or size < 0:
            chunks: list[bytes] = []
            while True:
                c = self.read(262_144)
                if not c:
                    break
                chunks.append(c)
            return b"".join(chunks)
        if size == 0:
            return b""
        if len(self._out_buf) < size and not self.eof:
            self._pump(size)
        out = bytes(self._out_buf[:size])
        del self._out_buf[: len(out)]
        return out


_STREAM_MAGIC: dict[str, bytes] = {"gzip": b"\x1f\x8b", "bz2": b"BZh", "xz": b"\xfd7zXZ\x00"}
