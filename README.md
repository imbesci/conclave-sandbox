# conclave-sandbox

The sandbox namespace of Conclave: a computer for each task, offered to agents as MCP tools (the approach Ramp
describes for Laminar), running on Agent Sandbox warm pools on EKS Fargate.

Writing code here? Follow [AGENTS.md](AGENTS.md).

## Tools (`sandbox.*`)

| Tool | What it does |
|---|---|
| `acquire` | Start or return this conversation's, run's or subagent's sandbox; optionally restore a snapshot artifact |
| `seed_from_parent` | For a subagent: copy named files from its lead's working folder into its own |
| `copy_from_subagent` | For a lead: copy named files out of one of its subagents' working folders, also of one that is done |
| `load_data` | Copy an exported artifact in (default `data/<name>`) |
| `python` | Run Python (pandas, numpy, duckdb, matplotlib, scipy, statsmodels) |
| `exec` | Run a shell command; of long output the start and the end come back. `background=true` returns a job id |
| `job_status` | State, exit code and log tail of a background job |
| `write_file`, `read_file`, `list_files` | Files in the work folder |
| `export` | Save a file as an artifact the space can see |
| `office_inspect` | Inspect Word (`.docx`/`.doc`/`.odt`), Excel (`.xlsx`/`.xlsm`/`.xlsb`/`.xls`/`.csv`), or PowerPoint (`.pptx`/`.ppt`/`.odp`/`.odg`) files via Extend-HQ's Rust processors (`extend-pages`, `duke-sheets`, `extend-slides`) |
| `office_preview_slides` | Render approximate offline PNG/JPEG slide previews and a geometric/visual QA report for a `.pptx` deck so vision-capable models can visually verify layout, spacing, and contrast |
| `office_export_html` | Extract structured HTML, Markdown, or CSV tables from Word, PowerPoint, or Excel files via Extend-HQ |
| `office_create` | Create styled `.docx`, `.xlsx` (live evaluated formulas via DukeSheets), or `.pptx` (native DrawingML tables & speaker notes) files with Conclave provenance & DLP guards |
| `office_mutate` | Edit, update, or mutate OOXML `.docx`/`.pptx` or Excel `.xlsx`/`.xlsm`/`.xlsb`/`.xls` files (in `/work` or by `artifact_id`; legacy `.doc`/`.ppt` and `.odt`/`.odp` are inspect/extract-only) with round-trip Extend-HQ verification, live Excel recalculation & approval gating |
| `render_deliverable` | Generate a deterministic, provenance-watermarked `.docx` Word memo, `.xlsx` financial model (live evaluated safe formulas via DukeSheets), `.pptx` IC memo deck, or multi-page `.pdf` IC memo |
| `snapshot` | Save the whole work folder as an artifact |
| `release` | Shut the sandbox down (not for subagents, whose sandbox ends with their run) |

## Rules

- **One session per conversation, background run or subagent.** Follow-up questions share their conversation's session. A
  subagent gets a sandbox of its own, so it can't overwrite its lead's or a sibling's variables and files, and sees none
  of them unless it copies named files in with `seed_from_parent`. Its files are kept while it is paused, for example
  while an export waits for approval, or once it is done, and deleted when the whole run ends: until then its lead can copy files out of it with
  `copy_from_subagent`, or give it more to do. One that is done holds no sandbox. A new epoch never reuses an old sandbox.
- **On the record.** What happens to a session and its sandboxes (opened, used by a follow-up question, created, seeded,
  files collected by a lead, paused, closed, destroyed) goes to core's audit trail as ids and counts. Each event is written to the state database
  first and stays there until core has it, so an outage of core delays the trail, loses nothing
  and leaves the time of each event as it was.
- **No credentials, no route to data.** Data goes in only as artifacts the data servers exported. An
  artifact loads only if it belongs to this space and the epoch may read every label on it; forbidden,
  foreign and missing artifacts get the same answer.
- **Labels follow the data.** A sandbox's label set is the union of everything that went in: loaded
  artifacts, plus the task tree's context labels whenever the agent writes a file or runs code (what it
  sends may contain what it has read). Everything that comes out (command output, file contents, listings,
  exports, snapshots) carries the whole set and is reported to core as a read.
- **Revocation stops it at once.** Every call reads the epoch fresh; the reaper releases sandboxes of revoked
  epochs and idle ones, and each claim has a hard shutdown time as a backstop.
- **Paths stay in `/work`.** Absolute paths and `..` are refused before anything reaches the sandbox.

## Isolation on AWS

```
agents ns ──MCP──▶ sandbox-mcp (EC2) ──Kubernetes exec API──▶ executor pod (Fargate microVM, "sandboxes" ns)
                         │                                            │
                         └── S3 artifacts, state DB, core             └── only to egress proxy ──▶ allowlist
```

- Each executor is its own Fargate microVM: no instance metadata service, no node to escape to, no service
  account token (`automountServiceAccountToken: false`).
- Fargate doesn't enforce NetworkPolicy, so the executor's network is its **security group** (a
  `SecurityGroupPolicy`): no inbound, outbound only to the egress proxy pods on 3128.
- **No DNS.** Executors run with `dnsPolicy: None` and reach the proxy by a fixed ClusterIP, so DNS can't
  be used to smuggle data out. The proxy (Envoy) accepts HTTPS `CONNECT` only, to `egress.allowed`
  host:port pairs (empty by default, so nothing gets out), resolves names itself, refuses private address
  ranges, and logs every attempt.
- Root filesystem read-only, non-root user, all capabilities dropped, `restricted` pod security,
  `/work` and `/tmp` on size-limited emptyDirs.
- sandbox-mcp reaches executors only through the Kubernetes exec API. Its Role allows claims and
  `pods/exec` in the executor namespace and nothing else.
- Warm pools (`SandboxWarmPool`) keep executors ready, so a claim binds in about a second instead of
  waiting for a Fargate cold start.

## Backends

| `CONCLAVE_SANDBOX_BACKEND` | Use |
|---|---|
| `kubernetes` | Production: `SandboxClaim` against a warm pool (`extensions.agents.x-k8s.io/v1beta1`) |
| `docker` | One host: `--network none`, read-only root, capped memory, CPU and processes |
| `local` | Laptops and tests: a folder and a subprocess, no network via a user namespace. Not a security boundary |

Files move through the command channel as base64 (`head -c N | base64 -d`), so the same recipes work on
every backend and no transport has to signal end-of-input.

## Rolling out subagent sessions

Migration `0004` and core's `sub:` scope keys belong together. The order that works throughout:

1. **Apply migration `0004`** with the new image and leave the running servers as they are:
   `conclave-store-migrate sandbox_mcp --url "$ADMIN_URL/<state db>"`. The previous version keeps working on it. Without it,
   the database allows one sandbox per run, so a subagent that asks for its own gets an error.
2. **Deploy core.** From here on subagents get sessions of their own, also from the previous sandbox version.
3. **Deploy this chart.** Its migration hook finds nothing left to do. The new version needs a core that takes
   `/v1/sandbox-audit`; events wait in the state database until there is one.

## Run the tests

Needs Postgres on `localhost:5432` and conclave-core checked out next to this repo.

```sh
git clone https://github.com/imbesci/conclave-core ../conclave-core
uv sync --all-packages
uv run pytest
```

The integration tests boot core and sandbox-mcp on the local backend and check: a labeled CSV goes in,
Python sums it, the export carries its label and core's read log records it; artifacts with labels the
room can't read, from another space, or missing are refused identically; follow-up questions share a sandbox and
subagents don't; no network; timeouts; path escapes; background jobs; snapshot and restore keep labels;
a revocation stops a token mid-life.

## Images

- `Dockerfile`: sandbox-mcp and the reaper (build from the folder holding both repos).
- `images/executor`: the executor, Python with data libraries and no pip at run time.
