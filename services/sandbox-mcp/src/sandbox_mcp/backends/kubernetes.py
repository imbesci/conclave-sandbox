"""Kubernetes backend: Agent Sandbox claims, served from a warm pool of executor pods on EKS Fargate.

Each sandbox is a SandboxClaim against a SandboxWarmPool (extensions.agents.x-k8s.io/v1beta1), so a ready pod is
bound in well under a second. On Fargate every pod is its own microVM with no instance metadata service; the
pods get no service account token, and a SecurityGroupPolicy limits their network to the egress proxy.

sandbox-mcp never talks to the pod over the network. Commands go through the Kubernetes exec API, which its
service account may use only in the sandboxes namespace.
"""

from __future__ import annotations

import asyncio
import contextlib
import copy
import logging
import os
import threading
import time
from datetime import UTC, datetime, timedelta

from sandbox_mcp.backends.base.backend import Backend
from sandbox_mcp.backends.base.limits import MAX_STREAM_BYTES, TOO_MUCH, WORKDIR
from sandbox_mcp.backends.base.paths import ExecHandshakeError
from sandbox_mcp.backends.base.results import ExecResult

log = logging.getLogger("conclave.sandbox.k8s")

GROUP_EXT = "extensions.agents.x-k8s.io"
GROUP_CORE = "agents.x-k8s.io"
VERSION = "v1beta1"
PING_SECONDS = 20.0


def claim_manifest(namespace: str, sandbox_id: str, pool: str, lifetime: timedelta) -> dict:
    shutdown = (datetime.now(UTC) + lifetime).strftime("%Y-%m-%dT%H:%M:%SZ")
    return {
        "apiVersion": f"{GROUP_EXT}/{VERSION}",
        "kind": "SandboxClaim",
        "metadata": {
            "name": f"sbx-{sandbox_id}",
            "namespace": namespace,
            "labels": {"conclave/sandbox": sandbox_id},
        },
        "spec": {
            "warmPoolRef": {"name": pool},
            "lifecycle": {"shutdownTime": shutdown, "shutdownPolicy": "Delete"},
            "additionalPodMetadata": {"labels": {"conclave/sandbox": sandbox_id}},
        },
    }


def parse_pools(spec: str) -> dict[str, str]:
    """``python=conclave-python,analytics=conclave-analytics`` -> {template: warm pool}."""
    out = {}
    for part in filter(None, (p.strip() for p in spec.split(","))):
        template, _, pool = part.partition("=")
        out[template.strip()] = pool.strip()
    return out


class KubernetesBackend(Backend):
    name = "kubernetes"

    def __init__(
        self,
        namespace: str | None = None,
        pools: dict[str, str] | None = None,
        lifetime_hours: float | None = None,
        api=None,
    ) -> None:
        self.namespace = namespace or os.environ.get("CONCLAVE_SANDBOX_NAMESPACE", "sandboxes")
        self.pools = pools or parse_pools(os.environ.get("CONCLAVE_SANDBOX_POOLS", "python=conclave-python"))
        self.lifetime = timedelta(
            hours=lifetime_hours or float(os.environ.get("CONCLAVE_SANDBOX_MAX_HOURS", "8"))
        )
        self._api = api
        self._api_lock = threading.Lock()
        self._exec_local = threading.local()

    def _clients(self):
        if self._api is None:
            with self._api_lock:
                if self._api is None:
                    from kubernetes import client, config

                    try:
                        config.load_incluster_config()
                    except config.ConfigException:
                        config.load_kube_config()
                    api_client = client.ApiClient()
                    self._api = (
                        client.CustomObjectsApi(api_client=api_client),
                        client.CoreV1Api(api_client=api_client),
                    )
        return self._api

    def _exec_core(self):
        """Return ``(CoreV1Api, release_fn)`` backed by a thread-local lightweight ``ApiClient`` wrapper.

        ``kubernetes.stream.stream()`` temporarily swaps ``api_client.call_api`` while opening the
        WebSocket. Reusing one shallow-cloned ``ApiClient`` per worker thread that shares the parent's
        ``rest_client`` (and its ``urllib3.PoolManager``) keeps concurrent execs and REST calls completely
        isolated without constructing/closing a fresh ``RESTClientObject`` + SSL context on every exec.
        """
        _, core = self._clients()
        from kubernetes import client

        if isinstance(core, client.CoreV1Api):
            base = core.api_client
            cached = getattr(self._exec_local, "exec_core", None)
            if cached is None or getattr(self._exec_local, "base", None) is not base:
                api_client = copy.copy(base)
                api_client.default_headers = dict(base.default_headers)
                api_client._pool_lock = threading.Lock()
                api_client._pool = None
                cached = client.CoreV1Api(api_client=api_client)
                self._exec_local.exec_core = cached
                self._exec_local.base = base
            return cached, (lambda: None)
        return core, (lambda: None)

    async def create(self, sandbox_id: str, template: str) -> dict:
        if template not in self.pools:
            raise ValueError(f"unknown template {template}")
        return await asyncio.to_thread(self._create_sync, sandbox_id, self.pools[template])

    def _create_sync(self, sandbox_id: str, pool: str) -> dict:
        custom, core = self._clients()
        body = claim_manifest(self.namespace, sandbox_id, pool, self.lifetime)
        name = body["metadata"]["name"]
        custom.create_namespaced_custom_object(GROUP_EXT, VERSION, self.namespace, "sandboxclaims", body)
        deadline = time.monotonic() + float(os.environ.get("CONCLAVE_SANDBOX_CLAIM_TIMEOUT", "90"))
        delay = 0.05
        while time.monotonic() < deadline:
            claim = custom.get_namespaced_custom_object(
                GROUP_EXT, VERSION, self.namespace, "sandboxclaims", name
            )
            sandbox_name = ((claim.get("status") or {}).get("sandbox") or {}).get("name")
            if sandbox_name:
                sandbox = custom.get_namespaced_custom_object(
                    GROUP_CORE, VERSION, self.namespace, "sandboxes", sandbox_name
                )
                selector = (sandbox.get("status") or {}).get("selector")
                if selector:
                    pods = core.list_namespaced_pod(self.namespace, label_selector=selector).items
                    ready = [
                        p
                        for p in pods
                        if p.status.phase == "Running"
                        and all(c.ready for c in (p.status.container_statuses or []))
                    ]
                    if ready:
                        return {
                            "claim": name,
                            "sandbox": sandbox_name,
                            "pod": ready[0].metadata.name,
                            "namespace": self.namespace,
                        }
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                break
            time.sleep(min(delay, remaining))
            delay = min(0.5, delay * 2.0)
        custom.delete_namespaced_custom_object(GROUP_EXT, VERSION, self.namespace, "sandboxclaims", name)
        raise TimeoutError("no sandbox became ready in time")

    def handle_for(self, sandbox_id: str) -> dict:
        return {"claim": f"sbx-{sandbox_id}", "namespace": self.namespace}

    def runner_config(self, handle: dict) -> dict:
        return {**super().runner_config(handle), "cleanup_work": True, "own_pids": True}

    async def list_sandboxes(self) -> list[tuple[str, dict]]:
        return await asyncio.to_thread(self._list_sandboxes_sync)

    def _list_sandboxes_sync(self) -> list[tuple[str, dict]]:
        custom, _ = self._clients()
        resp = custom.list_namespaced_custom_object(
            GROUP_EXT, VERSION, self.namespace, "sandboxclaims", label_selector="conclave/sandbox"
        )
        out: list[tuple[str, dict]] = []
        for item in (resp or {}).get("items") or []:
            meta = item.get("metadata") or {}
            name = meta.get("name")
            sbx_id = (meta.get("labels") or {}).get("conclave/sandbox")
            if sbx_id and name:
                out.append((str(sbx_id), {"claim": str(name), "namespace": self.namespace}))
        return out

    async def alive(self, handle: dict) -> bool:
        """False when the pod is missing, terminating, evicted, or not ready."""
        return await asyncio.to_thread(self._alive_sync, handle)

    def _alive_sync(self, handle: dict) -> bool:
        from kubernetes.client.exceptions import ApiException

        pod_name = handle.get("pod") if isinstance(handle, dict) else None
        ns = (handle.get("namespace") if isinstance(handle, dict) else None) or self.namespace
        if not pod_name:
            return False
        _, core = self._clients()
        try:
            pod = core.read_namespaced_pod(pod_name, ns)
        except ApiException as exc:
            if exc.status in (404, 410):
                return False
            raise
        meta = getattr(pod, "metadata", None)
        if getattr(meta, "deletion_timestamp", None) is not None:
            return False
        st = getattr(pod, "status", None)
        if not st or getattr(st, "phase", None) != "Running":
            return False
        if getattr(st, "reason", None) == "Evicted":
            return False
        statuses = getattr(st, "container_statuses", None) or []
        return bool(statuses) and all(bool(getattr(c, "ready", False)) for c in statuses)

    async def run(
        self,
        handle: dict,
        script: str,
        timeout: int,
        stdin: str | None = None,
        *,
        trusted: bool = False,
        cpu_seconds: int | None = None,
    ) -> ExecResult:
        return await asyncio.to_thread(self._run_sync, handle, script, timeout, stdin)

    def _run_sync(self, handle: dict, script: str, timeout: int, stdin: str | None) -> ExecResult:
        from kubernetes.stream import stream

        exec_core, close_client = self._exec_core()
        try:
            resp = stream(
                exec_core.connect_get_namespaced_pod_exec,
                handle["pod"],
                handle["namespace"],
                container="executor",
                command=["timeout", "-s", "KILL", str(timeout), "sh", "-c", f"cd {WORKDIR} && {script}"],
                stdin=stdin is not None,
                stdout=True,
                stderr=True,
                tty=False,
                _preload_content=False,
            )
        except Exception as exc:
            log.warning("kubernetes exec handshake failed for pod %s: %s", handle.get("pod"), exc)
            raise ExecHandshakeError("sandbox exec handshake failed") from exc
        finally:
            close_client()
        out: list[str] = []
        err: list[str] = []
        room = {"out": MAX_STREAM_BYTES, "err": MAX_STREAM_BYTES}

        def take() -> bool:
            """Collect what has arrived; false once a stream has brought more than this server is willing to hold."""
            if resp.peek_stdout():
                out.append(resp.read_stdout())
                room["out"] -= len(out[-1])
            if resp.peek_stderr():
                err.append(resp.read_stderr())
                room["err"] -= len(err[-1])
            return min(room.values()) >= 0

        stdin_chunk = 65_536
        try:
            deadline = time.monotonic() + timeout + 15
            if stdin is not None and stdin:
                pos = 0
                total_in = len(stdin)
                while pos < total_in and resp.is_open() and time.monotonic() < deadline:
                    resp.write_stdin(stdin[pos : pos + stdin_chunk])
                    pos += stdin_chunk
                    if pos < total_in:
                        resp.update(timeout=0)
                        if not take():
                            return ExecResult(1, "", TOO_MUCH)
            next_ping = time.monotonic() + PING_SECONDS
            while resp.is_open() and time.monotonic() < deadline:
                resp.update(timeout=1)
                if time.monotonic() >= next_ping:
                    next_ping = time.monotonic() + PING_SECONDS
                    with contextlib.suppress(Exception):
                        resp.sock.ping()
                if not take():
                    return ExecResult(1, "", TOO_MUCH)
            take()
            code = resp.returncode
        finally:
            resp.close()
        code = -9 if code is None else code
        return ExecResult(code, "".join(out), "".join(err), timed_out=code in (137, -9))

    async def destroy(self, handle: dict) -> None:
        await asyncio.to_thread(self._destroy_sync, handle)

    def _destroy_sync(self, handle: dict) -> None:
        from kubernetes.client.exceptions import ApiException

        custom, _ = self._clients()
        try:
            custom.delete_namespaced_custom_object(
                GROUP_EXT, VERSION, handle["namespace"], "sandboxclaims", handle["claim"]
            )
        except ApiException as exc:
            if exc.status != 404:
                raise
