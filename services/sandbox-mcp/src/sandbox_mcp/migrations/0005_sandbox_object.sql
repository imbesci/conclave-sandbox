-- One table for every storage object a session owns: its file copies ("blob") and its save manifests ("manifest").
--
-- They were two tables, sandbox_blob and sandbox_manifest, with the same key and the same job: an object is registered
-- here before it is written, so clean-up and closing a session delete every object with DeleteObject alone, and a
-- session is closed only once no row is left.
--
-- Not a rolling change: the old tables go in the same step, so servers of the previous version must be stopped first.
-- Safe to run again: what exists is kept, and rows already copied are skipped.

set local lock_timeout = '10s';

create table if not exists sandbox_object (
  session_id   text not null references sandbox_session on delete cascade,
  uri          text not null,
  kind         text not null check (kind in ('blob', 'manifest')),
  sha256       text not null default '',
  bytes        bigint not null default 0,
  uploaded     boolean not null default false,  -- a blob can't be reused until its upload is known to have succeeded
  last_ref_seq int not null default 0,          -- blobs only: the last committed save that refers to it
  save_seq     int not null default 0,          -- manifests only: the save it was written for
  created_at   timestamptz not null default now(),
  last_used_at timestamptz not null default now(),
  primary key (session_id, uri),
  check (
    (kind = 'blob' and save_seq = 0)
    or (kind = 'manifest' and sha256 = '' and bytes = 0 and uploaded = false and last_ref_seq = 0)
  )
);
create index if not exists sandbox_object_blob_sha on sandbox_object (session_id, sha256) where kind = 'blob' and uploaded;
create index if not exists sandbox_object_blob_gc
  on sandbox_object (session_id, last_ref_seq, last_used_at) where kind = 'blob';
create index if not exists sandbox_object_man_gc
  on sandbox_object (session_id, save_seq, created_at) where kind = 'manifest';
grant select, insert, update, delete on sandbox_object to conclave_sandbox_mcp;

-- Every row comes along: a row left behind would be an object in storage that nothing deletes any more.
do $$
begin
  if to_regclass('sandbox_blob') is not null then
    insert into sandbox_object (session_id, uri, kind, sha256, bytes, uploaded, last_ref_seq, save_seq,
                                created_at, last_used_at)
    select session_id, uri, 'blob', sha256, bytes, uploaded, last_ref_seq, 0, created_at, last_used_at
    from sandbox_blob
    on conflict (session_id, uri) do nothing;
  end if;
  if to_regclass('sandbox_manifest') is not null then
    insert into sandbox_object (session_id, uri, kind, sha256, bytes, uploaded, last_ref_seq, save_seq,
                                created_at, last_used_at)
    select session_id, uri, 'manifest', '', 0, false, 0, save_seq, created_at, created_at
    from sandbox_manifest
    on conflict (session_id, uri) do nothing;
  end if;
end $$;

drop table if exists sandbox_blob;
drop table if exists sandbox_manifest;
