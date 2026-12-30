-- Performance indexes for hot session cell lookup, session.used deduplication, and find_by_last_task hint queries.
-- Safe to run repeatedly; matches queries in store.py (cells, note_use, find_by_last_task).

set local lock_timeout = '10s';

create index if not exists sandbox_cell_session_at
  on sandbox_cell (session_id, at desc);

create index if not exists sandbox_event_note_use
  on sandbox_event (root_task_id, task_id, session_id, tool);

create index if not exists sandbox_session_open_last_task
  on sandbox_session (last_task_id, last_used_at desc)
  where state not in ('closing', 'closed', 'failed') and last_task_id is not null;

create index if not exists sandbox_session_open_owner_task
  on sandbox_session (owner_task_id, last_used_at desc)
  where state not in ('closing', 'closed', 'failed') and owner_task_id is not null;
