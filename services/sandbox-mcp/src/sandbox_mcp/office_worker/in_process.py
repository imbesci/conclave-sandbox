from __future__ import annotations

import asyncio
import base64
import json
import sys
from typing import Any

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office_worker.errors import _died, _safe_error_message
from sandbox_mcp.office_worker.in_sandbox import _decode_worker_response
from sandbox_mcp.office_worker.limits import (
    DEFAULT_WORKER_TIMEOUT_S,
    OfficeWorkerError,
    _apply_resource_limits,
    _get_semaphore,
)
from sandbox_mcp.office_worker.requests import _prov_to_dict, _run_request_safe, _sanitized_worker_env


async def run_office_worker(
    action: str,
    *,
    data: bytes | None = None,
    params: dict[str, Any] | None = None,
    provenance: DeliverableProvenance | None = None,
    timeout_s: float | None = None,
) -> dict[str, Any]:
    """Execute an Office operation inside a disposable, credential-free, resource-capped subprocess."""
    payload: dict[str, Any] = {
        "action": action,
        "params": params or {},
        "provenance": _prov_to_dict(provenance),
    }
    if data is not None:
        payload["data_b64"] = base64.b64encode(data).decode("ascii")
    stdin_bytes = json.dumps(payload, default=str).encode()

    eff_timeout = timeout_s if timeout_s is not None else DEFAULT_WORKER_TIMEOUT_S
    async with _get_semaphore():
        proc = await asyncio.create_subprocess_exec(
            sys.executable,
            "-m",
            "sandbox_mcp.office_worker.in_process",
            stdin=asyncio.subprocess.PIPE,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
            env=_sanitized_worker_env(),
        )
        try:
            stdout, stderr = await asyncio.wait_for(proc.communicate(stdin_bytes), timeout=eff_timeout)
        except TimeoutError as exc:
            proc.kill()
            await proc.wait()
            raise OfficeWorkerError("office processing timed out") from exc
        except asyncio.CancelledError:
            proc.kill()
            await proc.wait()
            raise

    if proc.returncode != 0:
        raise OfficeWorkerError(_died(proc.returncode, stderr.decode("utf-8", errors="replace")))
    return _decode_worker_response(stdout.decode("utf-8"))


def main() -> None:
    _apply_resource_limits()
    try:
        raw = sys.stdin.buffer.read()
        req = json.loads(raw.decode("utf-8"))
        res = _run_request_safe(req)
    except Exception as exc:
        res = {"ok": False, "error": _safe_error_message(exc)}
    sys.stdout.buffer.write(json.dumps(res, default=str).encode("utf-8"))
    sys.stdout.buffer.flush()


if __name__ == "__main__":
    main()
