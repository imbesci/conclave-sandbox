-- Deterministic provenance source snapshots keyed by (root_task_id, call_digest).
-- Allows embedded document citations in .xlsx/.docx/.pptx/.pdf deliverables to carry real
-- cited sources while staying byte-identical across approval wakes and sibling task reads.

create table if not exists sandbox_source_snapshot (
  root_task_id text not null,
  call_digest  text not null,
  sources      text[] not null default '{}',
  created_at   timestamptz not null default now(),
  primary key (root_task_id, call_digest)
);

do $$ begin
  if exists (select 1 from pg_roles where rolname = 'conclave_sandbox_mcp') then
    execute 'grant select, insert on sandbox_source_snapshot to conclave_sandbox_mcp';
  end if;
end $$;
