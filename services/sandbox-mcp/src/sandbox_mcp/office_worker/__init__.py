"""Isolated, credential-free worker for untrusted Office parsing, calculation, and mutation (H1, N9).

Supports two execution modes:
1. **Executor Sandbox mode (`run_office_in_executor`)** — preferred for all MCP tool calls:
   Streams an in-memory zipapp of `office.py` + `office_worker.py` and the request JSON over stdin
   into the task's isolated executor sandbox (`KubernetesBackend` Fargate microVM with zero SA token,
   zero `/var/run/secrets/conclave/*`, zero DNS, dedicated pod memory; `DockerBackend` `--network=none`
   container; or `LocalBackend` with `unshare -rn`, rlimits, and empty env). Nothing is written to `/work`.
2. **Hardened subprocess mode (`run_office_worker`)** — for standalone/unit invocation:
   Spawns a disposable child process with stripped env, bounded Rayon/Tokio/glibc threads/arenas,
   Linux `PR_SET_DUMPABLE=0`, OS `RLIMIT_CPU`/`RLIMIT_FSIZE`/`RLIMIT_AS`, and a parent wall-clock timeout.

Both modes enforce an `asyncio.Semaphore` concurrency cap (`CONCLAVE_OFFICE_MAX_CONCURRENT_WORKERS`, default 2)
so concurrent Office calls cannot stampede pod memory.
"""
