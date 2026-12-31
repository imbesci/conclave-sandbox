from __future__ import annotations

import json
import tempfile
import uuid
from pathlib import Path
from urllib.parse import urlparse

import psycopg
from conclave_mcp_kit import ArtifactStore, CoreClient
from sandbox_mcp.backends.local.backend import LocalBackend
from sandbox_mcp.config import Limits
from sandbox_mcp.server import create
from sandbox_mcp.snapshots.store import SnapshotStore
from sandbox_mcp.store.store import SandboxStore

from tests.conftest import (
    BASE,
    Served,
    _fresh_db,
    cleanup_sandbox_root,
    cleanup_temp_dir,
    register_sandbox_root,
    register_temp_dir,
)
from tests.sessions.saving.helpers import (
    _call,
    _force_kill_sandbox,
    _new_room,
    _new_task,
    _payload,
    _snap_files,
)


async def test_two_replicas_handoff_after_node_loss_and_shared_operation(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    (srv1, _, back1, _, _), (srv2, _, _, _, _) = isolated_env(replicas=2, shared_root=False)

    room = _new_room(core, s)
    t1 = _new_task(core, s, room)

    r1 = _payload(
        await _call(
            core,
            b,
            srv1.url,
            t1,
            "python",
            {"code": "open('r1.txt', 'w').write('from-replica-1')\nval = 10\nval"},
        )
    )
    assert r1["result"] == "10"
    sess_id = r1["session_id"]
    box1 = r1["sandbox_id"]

    srv1.stop()
    await _force_kill_sandbox(back1, box1)

    r2 = _payload(
        await _call(
            core,
            b,
            srv2.url,
            t1,
            "python",
            {"code": "txt = open('r1.txt').read()\nopen('r2.txt', 'w').write(txt + '+r2')\ntxt"},
        )
    )
    assert r2["session_id"] == sess_id
    assert r2["sandbox_id"] != box1
    assert r2["result"] == "from-replica-1"
    assert "restored" in r2.get("notice", "").lower()

    (sh1, _, _, _, _), (sh2, shm2, _, _, _) = isolated_env(replicas=2, shared_root=True)
    room2 = _new_room(core, s, name="Shared Replicas Room")
    t2 = _new_task(core, s, room2)
    a1 = _payload(await _call(core, b, sh1.url, t2, "write_file", {"path": "one.txt", "content": "1"}))
    a2 = _payload(await _call(core, b, sh2.url, t2, "write_file", {"path": "two.txt", "content": "2"}))
    assert a1["session_id"] == a2["session_id"] and a1["sandbox_id"] == a2["sandbox_id"]
    row = await shm2.store.session(a1["session_id"])
    assert set((row["snapshot_manifest"] or {}).keys()) == {"one.txt", "two.txt"}


async def test_epoch_change_background_run_and_security_protections(core, stack, isolated_env):
    s, b = stack["session"].url, stack["broker"].url
    served, mgr, backend, snaps, _ = isolated_env(limits=Limits(pool_size=0, blob_gc_seconds=0.0))
    sb = served.url

    room = _new_room(core, s, members=("ben",))
    t_e1 = _new_task(core, s, room)
    r_e1 = _payload(
        await _call(core, b, sb, t_e1, "write_file", {"path": "epoch1.txt", "content": "confidential-e1"})
    )
    sess_e1 = r_e1["session_id"]
    e1_files = [p for p in _snap_files(snaps) if sess_e1 in str(p)]
    assert len(e1_files) >= 2

    core.post(
        f"{s}/v1/principals",
        json={
            "principal_id": "carl_imm",
            "display_name": "Carl",
            "barrier": "public",
            "groups": ["research", "credit"],
        },
    ).raise_for_status()
    r_add = core.post(f"{s}/v1/spaces/{room}/members", json={"principal_id": "carl_imm", "added_by": "ana"})
    r_add.raise_for_status()
    t_e2 = _new_task(core, s, room)
    r_e2 = _payload(await _call(core, b, sb, t_e2, "list_files"))
    assert r_e2["session_id"] != sess_e1
    assert [f for f in r_e2["files"] if f["type"] == "file"] == []

    core.post(f"{s}/v1/tasks/{t_e1}/status", json={"status": "done"}).raise_for_status()
    up = await mgr.upkeep_once()
    assert sess_e1 in up["closed_scopes"]
    assert [p for p in _snap_files(snaps) if sess_e1 in str(p)] == []

    bg_room = _new_room(core, s, name="BG Room")
    bg_task = _new_task(core, s, bg_room)
    from tests.conftest import PREFIX

    with psycopg.connect(f"{BASE}/{PREFIX}_core", autocommit=True) as conn:
        conn.execute("update task set purpose = 'monitor' where task_id = %s", (bg_task,))
    r_bg1 = _payload(
        await _call(core, b, sb, bg_task, "write_file", {"path": "bg_step.txt", "content": "bg-alive"})
    )
    bg_sess = r_bg1["session_id"]
    assert (await mgr.store.session(bg_sess))["background"] is True
    assert [p for p in _snap_files(snaps) if bg_sess in str(p)]

    await _force_kill_sandbox(backend, r_bg1["sandbox_id"])
    r_bg2 = _payload(await _call(core, b, sb, bg_task, "read_file", {"path": "bg_step.txt"}))
    assert r_bg2["content"] == "bg-alive"

    core.post(f"{s}/v1/tasks/{bg_task}/status", json={"status": "cancelled"}).raise_for_status()
    up_bg = await mgr.upkeep_once()
    assert bg_sess in up_bg["closed_scopes"]
    assert [p for p in _snap_files(snaps) if bg_sess in str(p)] == []

    sec_room = _new_room(core, s, name="Sec Room")
    t_sec = _new_task(core, s, sec_room)
    r_sec = _payload(
        await _call(
            core,
            b,
            sb,
            t_sec,
            "python",
            {
                "code": (
                    "import os\n"
                    "open('legit.txt', 'w').write('clean')\n"
                    "os.symlink('/etc/hosts', 'link_hosts')\n"
                    "os.mkfifo('hang_pipe')\n"
                )
            },
        )
    )
    sec_sess = r_sec["session_id"]
    row_sec = await mgr.store.session(sec_sess)
    assert set((row_sec["snapshot_manifest"] or {}).keys()) == {"legit.txt"}
    await _force_kill_sandbox(backend, r_sec["sandbox_id"])
    r_sec2 = _payload(
        await _call(
            core,
            b,
            sb,
            t_sec,
            "python",
            {
                "code": (
                    "import json, os; json.dumps({"
                    "'legit': open('legit.txt').read(), "
                    "'has_link': os.path.lexists('link_hosts'), "
                    "'has_fifo': os.path.lexists('hang_pipe')})"
                )
            },
        )
    )
    assert json.loads(r_sec2["result"]) == {"legit": "clean", "has_link": False, "has_fifo": False}

    row_sec2 = await mgr.store.session(sec_sess)
    man_path = Path(urlparse(row_sec2["snapshot_uri"]).path)
    man_path.write_text(man_path.read_text().replace("legit.txt", "forged.txt"))
    await _force_kill_sandbox(backend, r_sec2["sandbox_id"])
    r_tamper = _payload(await _call(core, b, sb, t_sec, "list_files"))
    assert "no longer available" in r_tamper.get("notice", "").lower()
    assert [f for f in r_tamper["files"] if f["type"] == "file"] == []


async def test_kubernetes_pod_eviction_end_to_end_restores_in_new_pod(core, stack, world):
    """Simulate a Kubernetes pod eviction mid-session: SessionManager detects Evicted, deletes claim, restores into pod 2."""
    from types import SimpleNamespace

    from conclave_mcp_kit.migrate import apply_migrations as apply_store_migrations
    from conclave_mcp_kit.server import http_app as kit_http_app
    from sandbox_mcp.backends.kubernetes import KubernetesBackend

    tag = uuid.uuid4().hex[:8]
    db_name = f"conclave_sandbox_k8s_{tag}"
    admin_url = _fresh_db(db_name)
    apply_store_migrations(admin_url, "sandbox_mcp")
    host = BASE.split("@", 1)[-1]
    state_url = f"postgresql://conclave_sandbox_mcp@{host}/{db_name}"

    root = register_sandbox_root(tempfile.mkdtemp(prefix="sbx-k8s-root-"))
    snap_dir = register_temp_dir(tempfile.mkdtemp(prefix="sbx-k8s-snap-"))
    local = LocalBackend(root)
    pod_dirs: dict[str, dict] = {}
    evicted_pods: set[str] = set()
    deleted_claims: list[str] = []
    pod_counter = 0

    class FakeK8sCustom:
        def create_namespaced_custom_object(self, group, version, ns, plural, body):
            nonlocal pod_counter
            pod_counter += 1
            self.last_pod = f"pool-pod-{pod_counter}"

        def get_namespaced_custom_object(self, group, version, ns, plural, name):
            if plural == "sandboxclaims":
                return {"status": {"sandbox": {"name": self.last_pod}}}
            return {"status": {"selector": f"pod={self.last_pod}"}}

        def delete_namespaced_custom_object(self, group, version, ns, plural, name):
            deleted_claims.append(name)

    class FakeK8sCore:
        def list_namespaced_pod(self, ns, label_selector):
            pod_name = label_selector.split("=", 1)[1]
            pod = SimpleNamespace(
                metadata=SimpleNamespace(name=pod_name, deletion_timestamp=None),
                status=SimpleNamespace(
                    phase="Running", reason=None, container_statuses=[SimpleNamespace(ready=True)]
                ),
            )
            return SimpleNamespace(items=[pod])

        def read_namespaced_pod(self, name, ns):
            if name in evicted_pods:
                return SimpleNamespace(
                    metadata=SimpleNamespace(name=name, deletion_timestamp=None),
                    status=SimpleNamespace(
                        phase="Failed", reason="Evicted", container_statuses=[SimpleNamespace(ready=False)]
                    ),
                )
            return SimpleNamespace(
                metadata=SimpleNamespace(name=name, deletion_timestamp=None),
                status=SimpleNamespace(
                    phase="Running", reason=None, container_statuses=[SimpleNamespace(ready=True)]
                ),
            )

    kb = KubernetesBackend(
        namespace="sandboxes", pools={"python": "conclave-python"}, api=(FakeK8sCustom(), FakeK8sCore())
    )
    orig_create = kb.create

    async def bridged_create(sandbox_id: str, template: str) -> dict:
        h = await orig_create(sandbox_id, template)
        pod_dirs[h["pod"]] = await local.create(h["pod"], template)
        return h

    async def bridged_run(handle, script, timeout, stdin=None, *, trusted=False, cpu_seconds=None):
        lh = pod_dirs[handle["pod"]]
        return await local.run(lh, script, timeout, stdin=stdin, trusted=trusted, cpu_seconds=cpu_seconds)

    kb.create = bridged_create
    kb.run = bridged_run
    kb.work_dir = lambda h: local.work_dir(pod_dirs[h["pod"]])
    kb.control_dir = lambda h: local.control_dir(pod_dirs[h["pod"]])
    kb.python = local.python
    kb.runner_config = lambda h: local.runner_config(pod_dirs[h["pod"]])

    snaps = SnapshotStore(f"file://{snap_dir}")
    snaps.base = f"file://{snap_dir}/sandbox-snapshots"
    srv = create(
        core=CoreClient("sandbox"),
        backend=kb,
        store=SandboxStore(state_url),
        artifacts=ArtifactStore(),
        snapshots=snaps,
        limits=Limits(pool_size=0),
    )
    served = Served(kit_http_app(srv), f"sandbox-k8s-{tag}")
    try:
        s, b, sb = stack["session"].url, stack["broker"].url, served.url
        room = _new_room(core, s, name="K8s Eviction Room")
        t1 = _new_task(core, s, room)

        r1 = _payload(
            await _call(
                core,
                b,
                sb,
                t1,
                "python",
                {"code": "open('output.csv', 'w').write('k,v\\n1,42\\n')\nstate = 'in-mem'\nstate"},
            )
        )
        assert r1["result"] == "in-mem"
        old_sbx = r1["sandbox_id"]
        old_pod = (await srv._sessions.store.sandbox(old_sbx))["handle"]["pod"]

        evicted_pods.add(old_pod)
        await local.destroy(pod_dirs[old_pod])

        r2 = _payload(
            await _call(
                core,
                b,
                sb,
                t1,
                "python",
                {
                    "code": "import json; json.dumps({'csv': open('output.csv').read(), 'has_state': 'state' in globals()})"
                },
            )
        )
        assert r2["sandbox_id"] != old_sbx
        assert f"sbx-{old_sbx}" in deleted_claims
        assert "restored" in r2.get("notice", "").lower()
        assert json.loads(r2["result"]) == {"csv": "k,v\n1,42\n", "has_state": False}
    finally:
        served.stop()
        cleanup_sandbox_root(root)
        cleanup_temp_dir(snap_dir)
        with psycopg.connect(f"{BASE}/postgres", autocommit=True) as conn:
            conn.execute(f"drop database if exists {db_name} with (force)")
