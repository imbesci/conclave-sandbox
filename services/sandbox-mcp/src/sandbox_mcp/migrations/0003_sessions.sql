-- One session per conversation, apart from the sandbox it happens to be running in.
--
-- A session is a chat, a thread in a room, or one background run. It outlives questions and it outlives sandboxes: when
-- nobody uses it, its files are put away and the sandbox is destroyed; when it comes back, it gets a clean one.
-- A sandbox is one container. It belongs to nobody until it is given to a session, and never goes back.
--
-- Only additions and wider checks, so servers of the previous version keep working while this one rolls out.

alter table sandbox alter column root_task_id drop not null;
alter table sandbox alter column space_id drop not null;
alter table sandbox alter column epoch drop not null;
alter table sandbox add column unreachable_since timestamptz;
alter table sandbox drop constraint if exists sandbox_status_check;
alter table sandbox add constraint sandbox_status_check
  check (status in ('starting', 'ready', 'active', 'stopping', 'released', 'failed'));
-- "ready" is a clean sandbox waiting for its first and only session.
alter table sandbox add constraint sandbox_ready_is_clean
  check (status <> 'ready' or (space_id is null and epoch is null and root_task_id is null and label_ids = '{}'));
alter table sandbox add constraint sandbox_in_use_has_an_owner
  check (status <> 'active' or (space_id is not null and epoch is not null));
create index sandbox_live on sandbox (status, created_at) where status <> 'released';

-- The rule that keeps people's data apart, held by the database and not only by the code that uses it: once a sandbox
-- has belonged to a space and epoch it can't belong to another, and once used it can't be handed out as clean.
create function sandbox_keep_owner() returns trigger language plpgsql as $$
begin
  if old.space_id is not null and (new.space_id is distinct from old.space_id or new.epoch is distinct from old.epoch) then
    raise exception 'a sandbox never changes hands';
  end if;
  if old.status in ('active', 'stopping', 'released', 'failed') and new.status in ('starting', 'ready') then
    raise exception 'a used sandbox is never handed out again';
  end if;
  if old.status in ('stopping', 'released', 'failed') and new.status = 'active' then
    raise exception 'a stopped sandbox never comes back';
  end if;
  if not (old.label_ids <@ new.label_ids) then
    raise exception 'labels only accumulate';
  end if;
  return new;
end $$;
create trigger sandbox_keep_owner before update on sandbox for each row execute function sandbox_keep_owner();

create table sandbox_session (
  session_id     text primary key,
  scope_key      text not null,              -- from core: chat, thread or run, with its space and epoch
  space_id       text not null,
  epoch          int not null,
  thread_root_id text,
  root_task_id   text not null,              -- the task that opened it; for a background run, the run
  started_by     text not null,
  background     boolean not null default false,
  template       text not null default 'python',
  state          text not null default 'waiting' check (state in
    ('waiting', 'starting', 'ready', 'busy', 'idle', 'saving', 'stopped', 'closing', 'closed', 'failed')),
  sandbox_id     text references sandbox,
  label_ids      int[] not null default '{}', -- everything that ever entered it, through every sandbox it had
  cells          int not null default 0,      -- cells since Python last started
  variables      text[] not null default '{}',
  has_jobs       boolean not null default false,
  notice         text not null default '',    -- what the agent must know about what was lost
  notice_seq     int not null default 0,
  reset_marker   bigint not null default 0,
  switch_by      text,                        -- who is starting or saving it, and until when they may take
  switch_until   timestamptz,
  save_failures  int not null default 0,
  save_seq       int not null default 0,      -- monotonically bumped on every committed incremental save
  save_state     text not null default 'none' check (save_state in ('none', 'saved', 'partial', 'failed')),
  save_error     text not null default '',
  unsaved_files  text[] not null default '{}',
  waiting_for    text check (waiting_for in ('person', 'background', 'all')),
  waiting_since  timestamptz,
  waiting_until  timestamptz,
  snapshot_uri   text,
  snapshot_sha   text,
  snapshot_bytes bigint,
  snapshot_files int,
  snapshot_left_out text[] not null default '{}',
  snapshot_manifest jsonb not null default '{}'::jsonb,
  snapshot_at    timestamptz,
  snapshot_pending text,                      -- being written; deleted if that never finishes
  created_at     timestamptz not null default now(),
  last_used_at   timestamptz not null default now(),
  stopped_at     timestamptz,
  closed_at      timestamptz,
  close_reason   text
);
-- One conversation has one session.
create unique index sandbox_session_one_open on sandbox_session (scope_key) where state not in ('closing', 'closed', 'failed');
-- One sandbox serves one session. Sharing a sandbox between sessions would start by dropping this index, and only once
-- sessions inside one sandbox are walled off from each other.
create unique index sandbox_session_one_sandbox on sandbox_session (sandbox_id) where sandbox_id is not null;
create index sandbox_session_open on sandbox_session (state, last_used_at) where state <> 'closed';

create function sandbox_session_keep_scope() returns trigger language plpgsql as $$
begin
  if (new.scope_key, new.space_id, new.epoch) is distinct from (old.scope_key, old.space_id, old.epoch) then
    raise exception 'a session never changes hands';
  end if;
  if not (old.label_ids <@ new.label_ids) then
    raise exception 'labels only accumulate';
  end if;
  if old.state = 'closed' and new.state <> 'closed' then
    raise exception 'a closed session never comes back';
  end if;
  return new;
end $$;
create trigger sandbox_session_keep_scope before update on sandbox_session
  for each row execute function sandbox_session_keep_scope();

-- A session and its sandbox must be of the same space and epoch.
create function sandbox_session_same_owner() returns trigger language plpgsql as $$
begin
  if new.sandbox_id is not null and not exists (
    select 1 from sandbox where sandbox_id = new.sandbox_id and space_id = new.space_id and epoch = new.epoch
  ) then
    raise exception 'this sandbox belongs to another space or epoch';
  end if;
  return new;
end $$;
create trigger sandbox_session_same_owner before insert or update of sandbox_id on sandbox_session
  for each row execute function sandbox_session_same_owner();

-- What was loaded, so that a later question using the session is recorded as having read it.
create table sandbox_input (
  session_id  text not null references sandbox_session on delete cascade,
  artifact_id text not null,
  name        text not null,
  path        text not null default '',
  label_ids   int[] not null,
  at          timestamptz not null default now(),
  primary key (session_id, artifact_id)
);

-- Which labels and inputs core already has on record for each task tree using the session.
create table sandbox_session_task (
  session_id   text not null references sandbox_session on delete cascade,
  root_task_id text not null,
  label_ids    int[] not null default '{}',
  inputs       text[] not null default '{}',
  notice_seen  int not null default 0,
  first_at     timestamptz not null default now(),
  primary key (session_id, root_task_id)
);

-- The code of the steps still in Python's memory, so that evidence for a later step can show what it builds on.
create table sandbox_cell (
  session_id text not null references sandbox_session on delete cascade,
  cell_ref   text not null,
  task_id    text not null,
  code       text not null,
  at         timestamptz not null default now(),
  primary key (session_id, cell_ref)
);

-- Who is using a session right now. A server that dies stops renewing, and the lease runs out.
create table sandbox_lease (
  lease_id   text primary key,
  session_id text not null references sandbox_session on delete cascade,
  kind       text not null check (kind in ('run', 'use')),
  task_id    text not null,
  tool       text not null,
  at         timestamptz not null default now(),
  expires_at timestamptz not null
);
create index sandbox_lease_session on sandbox_lease (session_id, expires_at);
create unique index sandbox_lease_one_run on sandbox_lease (session_id) where kind = 'run';

-- The secrets of a sandbox's Python (control key and workspace marker). In a table of their own so nothing
-- that lists sandboxes can show them.
create table sandbox_worker (
  sandbox_id     text primary key references sandbox,
  generation     int not null,
  control_key    text not null,
  workspace_mark text not null default '',
  started_at     timestamptz not null default now()
);

-- Content-addressed file copies belonging to one session, under its own isolated prefix.
-- Each upload gets a unique URI under blobs/{sha256}-{nonce} so GC of an old copy can never race with
-- a concurrent re-upload of the same content. Registered before upload so GC and close_session delete
-- every object with DeleteObject alone (no ListBucket).
create table sandbox_blob (
  session_id   text not null references sandbox_session on delete cascade,
  sha256       text not null,
  uri          text not null,
  bytes        bigint not null,
  uploaded     boolean not null default false,
  last_ref_seq int not null default 0,
  created_at   timestamptz not null default now(),
  last_used_at timestamptz not null default now(),
  primary key (session_id, uri)
);
create index sandbox_blob_sha on sandbox_blob (session_id, sha256) where uploaded;
create index sandbox_blob_gc on sandbox_blob (session_id, last_ref_seq, last_used_at);

-- Immutable save manifests written for one session. sandbox_session.snapshot_uri is the live atomic pointer;
-- older or uncommitted manifests are deleted by GC or when the session closes.
create table sandbox_manifest (
  session_id text not null references sandbox_session on delete cascade,
  uri        text not null,
  save_seq   int not null,
  created_at timestamptz not null default now(),
  primary key (session_id, uri)
);
create index sandbox_manifest_gc on sandbox_manifest (session_id, save_seq, created_at);

alter table sandbox_event add column session_id text;
create index sandbox_event_session on sandbox_event (session_id, at) where session_id is not null;

grant select, insert, update on sandbox_session to conclave_sandbox_mcp;
grant select, insert, update, delete
  on sandbox_input, sandbox_session_task, sandbox_cell, sandbox_lease, sandbox_worker, sandbox_blob, sandbox_manifest
  to conclave_sandbox_mcp;
