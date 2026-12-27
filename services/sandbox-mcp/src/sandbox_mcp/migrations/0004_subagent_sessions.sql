-- A subagent works in a session and a sandbox of its own, next to its lead's.
--
-- Until now a run had one sandbox at a time, so subagents shared their lead's Python and working folder and overwrote
-- each other. A session now says what kind it is: a conversation, a background run, or a subagent ("sub"). A subagent's
-- session ends with its task, but like a conversation's its files are kept while it is paused.
--
-- Servers of the previous version keep working while this one rolls out: see sandbox_session_set_kind below. Apply this
-- before core starts to hand out "sub:" scope keys: until then one sandbox per run is all the database allows.

-- The rule from 0001. sandbox_session_one_open and sandbox_session_one_sandbox say what it was for, per session.
drop index if exists sandbox_one_per_task;

alter table sandbox_session add column session_kind text not null default 'conversation'
  check (session_kind in ('conversation', 'run', 'sub'));
alter table sandbox_session add column owner_task_id text;      -- the task whose end is the session's end
alter table sandbox_session add column parent_session_id text;  -- where its files were copied from, and at which save
alter table sandbox_session add column seed_seq int;
-- The last task that worked in it. A conversation's session outlives the question that opened it, so what happens to it
-- between calls (paused, closed) is on the account of whoever used it last.
alter table sandbox_session add column last_task_id text;
alter table sandbox_session add column last_root_task_id text;
-- In case core was ahead of us after all, "sub:" sessions exist already.
update sandbox_session set session_kind = case when scope_key like 'sub:%' then 'sub'
                                               when background then 'run' else 'conversation' end,
                           owner_task_id = case when scope_key like 'sub:%' then coalesce(owner_task_id, substr(scope_key, 5))
                                                when background then root_task_id end;
alter table sandbox_session add constraint sandbox_session_sub_has_an_owner
  check (session_kind <> 'sub' or owner_task_id is not null);

alter table sandbox_session drop constraint if exists sandbox_session_waiting_for_check;
alter table sandbox_session add constraint sandbox_session_waiting_for_check
  check (waiting_for in ('person', 'background', 'sub', 'all'));

-- A server of the previous version doesn't write the kind, but its scope key says it.
create function sandbox_session_set_kind() returns trigger language plpgsql as $$
begin
  if new.session_kind = 'conversation' then
    if new.scope_key like 'sub:%' then
      new.session_kind := 'sub';
      new.owner_task_id := coalesce(new.owner_task_id, substr(new.scope_key, 5));
    elsif new.background then
      new.session_kind := 'run';
      new.owner_task_id := coalesce(new.owner_task_id, new.root_task_id);
    end if;
  end if;
  return new;
end $$;
create trigger sandbox_session_set_kind before insert on sandbox_session
  for each row execute function sandbox_session_set_kind();

-- What a session is, and whose, never changes either.
create or replace function sandbox_session_keep_scope() returns trigger language plpgsql as $$
begin
  if (new.scope_key, new.space_id, new.epoch, new.session_kind, new.owner_task_id)
     is distinct from (old.scope_key, old.space_id, old.epoch, old.session_kind, old.owner_task_id) then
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

-- Events can be looked up by run, and something that happens to a session without a sandbox is recorded too.
alter table sandbox_event add column root_task_id text;
alter table sandbox_event alter column sandbox_id drop not null;
create index sandbox_event_root on sandbox_event (root_task_id, at) where root_task_id is not null;

-- What core's audit trail must hear about waits here until core has it, so an outage of core loses nothing.
alter table sandbox_event add column session_kind text;
alter table sandbox_event add column parent_session_id text;
alter table sandbox_event add column report_to_core boolean not null default false;
alter table sandbox_event add column reported_at timestamptz;  -- settled: core has it, or see report_error
alter table sandbox_event add column report_error text;        -- why core will never take it
create index sandbox_event_unreported on sandbox_event (event_id) where report_to_core and reported_at is null;

-- A hold on a session's saved files ("saved") isn't a use of its sandbox, and stays when the sandbox goes.
alter table sandbox_lease drop constraint if exists sandbox_lease_kind_check;
alter table sandbox_lease add constraint sandbox_lease_kind_check check (kind in ('run', 'use', 'saved'));

grant select, insert, update on sandbox_session, sandbox_event to conclave_sandbox_mcp;
grant usage on sequence sandbox_event_event_id_seq to conclave_sandbox_mcp;
