from __future__ import annotations

import json
import os
import socket
import struct


class _RunnerChannel:
    """The runner's side of the socket to its supervisor. A closed socket ends the process."""

    def __init__(self, fd: int) -> None:
        self.sock = socket.socket(fileno=fd)
        os.set_inheritable(fd, False)

    def exactly(self, n: int) -> bytes:
        data = b""
        while len(data) < n:
            part = self.sock.recv(n - len(data))
            if not part:
                os._exit(0)
            data += part
        return data

    def line(self) -> bytes:
        chunks: list[bytes] = []
        while True:
            part = self.sock.recv(65536, socket.MSG_PEEK)
            if not part:
                os._exit(0)
            nl = part.find(b"\n")
            if nl >= 0:
                chunks.append(self.exactly(nl + 1))
                return b"".join(chunks)
            chunks.append(self.exactly(len(part)))

    def next_job(self) -> tuple[dict[str, str], list[int]]:
        head, fds, _flags, _addr = socket.recv_fds(self.sock, 4, 2)
        if not head:
            os._exit(0)
        size = struct.unpack("!I", head + self.exactly(4 - len(head)) if len(head) < 4 else head)[0]
        spec = json.loads(self.exactly(size))
        job = {"cell": str(spec["cell"]), "code": str(spec["code"]), "begin": str(spec.get("begin") or "")}
        return job, fds

    def report(self, done: dict) -> None:
        try:
            self.sock.sendall(json.dumps(done, default=str).encode("utf-8", "replace") + b"\n")
            q_line = self.line().decode("utf-8", "replace").strip()
            q_nonce = q_line[2:] if q_line.startswith("Q:") else ""
            self.sock.sendall(json.dumps({"event": "quiesced", "nonce": q_nonce}).encode("utf-8") + b"\n")
        except OSError:
            os._exit(0)
