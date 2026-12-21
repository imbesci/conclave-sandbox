-- One sandbox per root task and epoch. label_ids only grows: it is the union of every label that went in,
-- and everything that comes out carries all of it.

create table sandbox (
  sandbox_id    text primary key,
  root_task_id  text not null,
  space_id      text not null,
  epoch         int not null,
  template      text not null,
  backend       text not null,
  handle        jsonb not null default '{}',
  label_ids     int[] not null default '{}',
  status        text not null default 'active' check (status in ('active', 'released')),
  created_at    timestamptz not null default now(),
  last_used_at  timestamptz not null default now(),
  released_at   timestamptz
);
create unique index sandbox_one_per_task on sandbox (root_task_id, epoch) where status = 'active';
create index sandbox_idle on sandbox (last_used_at) where status = 'active';

-- Every tool call, for audit and for drawing the task's path through the sandbox.
create table sandbox_event (
  event_id     bigserial primary key,
  sandbox_id   text not null references sandbox,
  task_id      text not null,
  tool         text not null,
  detail       jsonb not null default '{}',
  at           timestamptz not null default now()
);
create index sandbox_event_sandbox on sandbox_event (sandbox_id, at);

do $$ begin
  if not exists (select 1 from pg_roles where rolname = 'conclave_sandbox_mcp') then
    create role conclave_sandbox_mcp login nobypassrls;
  end if;
  if exists (select 1 from pg_roles where rolname = 'rds_iam') then
    execute 'grant rds_iam to conclave_sandbox_mcp';
  end if;
end $$;
grant select, insert, update on sandbox, sandbox_event to conclave_sandbox_mcp;
grant usage on sequence sandbox_event_event_id_seq to conclave_sandbox_mcp;
