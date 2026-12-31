"""One session per conversation, background run or subagent, apart from the sandbox it happens to be running in.

A session outlives questions and outlives sandboxes: changed files in ``/work`` are saved incrementally after every
mutating step and periodically during long steps as content-addressed blobs with an atomic manifest switch. Whenever a
sandbox is gone for any reason (idle pause, crash, kill, pod eviction, node loss, or replica takeover), the next call
starts a clean sandbox (preferring the warm pool), restores the latest committed manifest, and tells the agent that
files are back while Python variables were lost.

Every label and loaded input that ever enters a session accumulates on the session record and is synced to core's
``read_log`` for every later task tree that touches the session BEFORE any output or artifact is returned.
"""

from __future__ import annotations

import logging
import re
from typing import TypeVar

log = logging.getLogger("conclave.sandbox.sessions")


SERVER = "sandbox"


MAX_SEED_PATHS = 50


AUDIT_SECONDS = 5.0


AUDIT_ROUND_SECONDS = 30.0


_S3_CONCURRENCY = 16


SHA256 = re.compile(r"[0-9a-f]{64}")


T = TypeVar("T")
