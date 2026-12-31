from __future__ import annotations

from pathlib import Path
from urllib.parse import urlparse

import pytest
from sandbox_mcp.config import Limits

from tests.sessions.python.helpers import _call, _new_room, _new_task, _payload, _text


@pytest.fixture
def env(core, stack, world, custom_sandbox):
    """One sandbox server of our own, and short names for what a run does."""

    class Env:
        def start(self, **limits):
            limits = {"pool_size": 0, "max_total": 12, "max_per_person": 8, "queue_wait": 1.0, **limits}
            self.served, self.mgr, self.backend, self.snaps, self.db_url = custom_sandbox(
                limits=Limits(**limits)
            )
            self.core_url = stack["session"].url
            self.room = _new_room(core, self.core_url)
            return self

        def lead(self, room=None, who="ana"):
            return _new_task(core, self.core_url, room or self.room, who)

        def sub(self, parent):
            r = core.post(
                f"{self.core_url}/v1/tasks", json={"agent_role": "analyst", "parent_task_id": parent}
            )
            r.raise_for_status()
            return r.json()["task_id"]

        async def call(self, task, name, **args):
            return await _call(core, stack["broker"].url, self.served.url, task, name, args)

        async def ok(self, task, name, **args):
            r = await self.call(task, name, **args)
            assert not r.is_error, _text(r)
            return _payload(r)

        async def python(self, task, code):
            got = await self.ok(task, "python", code=code)
            assert got["exit_code"] == 0, got
            return got

        def finish(self, task, status="done"):
            core.post(f"{self.core_url}/v1/tasks/{task}/status", json={"status": status}).raise_for_status()

        async def session(self, session_id):
            return await self.mgr.store.session(session_id)

        async def blobs(self, session_id):
            rows = await self.mgr.store.all(
                "select uri from sandbox_object where session_id = %s and kind = 'blob'", session_id
            )
            return {Path(urlparse(r["uri"]).path) for r in rows}

        def manifest(self, sess):
            return Path(urlparse(sess["snapshot_uri"]).path)

        def details(self, task):
            r = core.get(f"{self.core_url}/v1/tasks/{task}/details", params={"viewer": "ana"})
            r.raise_for_status()
            return r.json()

        def events(self, task):
            """What core has on record for one task: (event, session, sandbox)."""
            found = self.details(task)["sandbox_events"]
            return [
                (e["event_kind"], e["session_id"], e["sandbox_id"]) for e in found if e["task_id"] == task
            ]

        def reset(self):
            r = core.post(
                f"{self.core_url}/v1/spaces/{self.room}/python-session/reset", json={"actor": "ana"}
            )
            r.raise_for_status()

    return Env()
