"""What every sandbox backend provides, and the remote recipes they share.

Backends only need to create, run a command, and destroy. Remote filesystem operations ship ``fs_ops.py`` + JSON
arguments over exact-byte-length stdin so the same symlink-safe logic runs locally, over ``docker exec``, and over
the open-stdin Kubernetes exec API with zero code duplication.
"""

from __future__ import annotations

import os

WORKDIR = "/work"


MAX_OUTPUT = 20_000


PART_BYTES = 4_000_000


SMALL_FILE_BYTES = 1_000_000


BATCH_MAX_FILES = 500


JOB_CPU_SECONDS = 8 * 3600


MAX_EXPORT_BYTES = int(os.environ.get("CONCLAVE_SANDBOX_MAX_EXPORT_BYTES", str(10_000_000)))


MAX_STREAM_BYTES = max(64_000_000, MAX_EXPORT_BYTES * 2)


TOO_MUCH = f"The command printed more than {MAX_STREAM_BYTES // 1_000_000} MB, so its output was cut off."


KEEP_BYTES = MAX_OUTPUT * 2


KILLED = (137, -9)
