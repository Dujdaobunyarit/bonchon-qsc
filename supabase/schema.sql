-- Q.S.C. dashboard — Supabase project bonchon-manager-game (gwzsjlxvvpuslevlfqdt),
-- shared with other Bonchon apps, so everything here is prefixed qsc_.
-- Applied as migration "qsc_dashboard_init" (see supabase_migrations.schema_migrations).
--
-- Tables are RLS-on with no policies and no grants to anon/authenticated:
-- the page reaches them only through the SECURITY DEFINER functions below,
-- which check a sign-in session token. Workbooks and templates live in the
-- private bucket qsc-files; the edge function qsc-files
-- (supabase/functions/qsc-files) hands signed-in users short-lived signed URLs.
--
-- Storage layout (bucket qsc-files):
--   templates/<name>              Excel/PowerPoint export templates (admins replace them)
--   uploads/<type>/<time>-<id>.xlsx  every uploaded original, kept as a backup
--   datasets/<type>/<time>-<id>.xlsx the merged working file (old ones are deleted)
--
-- Users:
--   add (sets own password, min. 6 chars, at first sign-in):
--     insert into public.qsc_users(username) values ('name or e-mail');
--   reset a password:
--     update public.qsc_users set pw_hash = null where username = 'name';
--     delete from public.qsc_sessions where username = 'name';
--   admins (may replace templates): update public.qsc_users set is_admin = true where username = 'name';

create table public.qsc_users(
  username text primary key,
  pw_hash text,                      -- bcrypt; null until the user sets it at first sign-in
  is_admin boolean not null default false,
  created_at timestamptz not null default now()
);
create table public.qsc_sessions(
  token uuid primary key default gen_random_uuid(),
  username text not null references public.qsc_users(username) on delete cascade,
  expires_at timestamptz not null default now() + interval '30 days'
);
create table public.qsc_datasets(          -- the current workbook per slot
  type text primary key check (type in ('report','om','comment','organization')),
  path text not null,
  filename text not null,
  size bigint not null default 0,
  keep boolean not null default false,     -- path is also an original upload: never delete
  updated_at timestamptz not null default now(),
  updated_by text
);
create table public.qsc_uploads(           -- every uploaded original, kept as a backup
  id bigint generated always as identity primary key,
  type text not null,
  filename text not null,
  path text not null,
  size bigint not null,
  uploaded_at timestamptz not null default now(),
  uploaded_by text
);
alter table public.qsc_users enable row level security;
alter table public.qsc_sessions enable row level security;
alter table public.qsc_datasets enable row level security;
alter table public.qsc_uploads enable row level security;
revoke all on public.qsc_users, public.qsc_sessions, public.qsc_datasets, public.qsc_uploads from anon, authenticated;

-- Functions (full bodies in the migration):
--   qsc_auth(token) -> username or raises not_logged_in   (internal, not callable by anon)
--   qsc_whoami(token) -> {ok, user, admin}
--   qsc_login(user, pw) -> {ok, token, user} | {ok:false, set_password:true}
--   qsc_set_first_password(user, pw) -> {ok, token} | {ok:false, error:'short'}
--   qsc_logout(token)
--   qsc_datasets_list(token) -> [{type, path, filename, size, updatedAt, updatedBy}]
--   qsc_dataset_set(token, type, prev_path, path, filename, size, keep, original_path, original_size)
--     -> {ok, old_path} | {ok:false, conflict:true}  (compare-and-set: refuses if
--        someone replaced the slot since prev_path was read; logs the original upload)

insert into storage.buckets(id, name, public, file_size_limit)
values ('qsc-files', 'qsc-files', false, 52428800)   -- private, 50 MB per file
on conflict (id) do nothing;
