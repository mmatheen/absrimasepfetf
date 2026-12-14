-- ABS Group Payroll: schema as applied to Supabase project nmzxcuslnnddgacxxrvv (2026-12-14).
-- Users allowed into the app. The owner's email becomes admin; everyone else waits for admin approval.
create table public.app_users (
  user_id uuid primary key references auth.users(id) on delete cascade,
  email text not null,
  name text,
  role text not null default 'staff' check (role in ('admin','staff','viewer')),
  approved boolean not null default false,
  created_at timestamptz not null default now()
);
alter table public.app_users enable row level security;

create or replace function public.is_approved() returns boolean language sql stable security definer set search_path = public as $$
  select exists(select 1 from public.app_users where user_id = auth.uid() and approved) $$;
create or replace function public.can_write() returns boolean language sql stable security definer set search_path = public as $$
  select exists(select 1 from public.app_users where user_id = auth.uid() and approved and role in ('admin','staff')) $$;
create or replace function public.is_admin() returns boolean language sql stable security definer set search_path = public as $$
  select exists(select 1 from public.app_users where user_id = auth.uid() and approved and role = 'admin') $$;

create or replace function public.handle_new_user() returns trigger language plpgsql security definer set search_path = public as $$
declare owner boolean;
begin
  owner := lower(new.email) = 'mm.matheen@gmail.com';
  insert into public.app_users(user_id, email, name, role, approved)
  values (new.id, new.email, coalesce(new.raw_user_meta_data->>'name', ''), case when owner then 'admin' else 'staff' end, owner);
  return new;
end $$;
create trigger on_auth_user_created after insert on auth.users for each row execute function public.handle_new_user();

create or replace function public.auto_confirm_owner() returns trigger language plpgsql security definer set search_path = public, auth as $$
begin
  if lower(new.email) = 'mm.matheen@gmail.com' and new.email_confirmed_at is null then new.email_confirmed_at := now(); end if;
  return new;
end $$;
create trigger auto_confirm_owner before insert on auth.users for each row execute function public.auto_confirm_owner();

create or replace function public.set_user_access(target uuid, new_role text, is_approved boolean) returns void
language plpgsql security definer set search_path = public, auth as $$
begin
  if not public.is_admin() then raise exception 'Only an admin can change user access'; end if;
  if target = auth.uid() then raise exception 'You cannot change your own access'; end if;
  if new_role not in ('admin','staff','viewer') then raise exception 'Bad role'; end if;
  update public.app_users set role = new_role, approved = is_approved where user_id = target;
  if is_approved then update auth.users set email_confirmed_at = coalesce(email_confirmed_at, now()) where id = target; end if;
end $$;

create policy "users see themselves, admins see all" on public.app_users for select to authenticated using (user_id = auth.uid() or public.is_admin());
create policy "admins manage users" on public.app_users for update to authenticated using (public.is_admin()) with check (public.is_admin());
create policy "admins remove users" on public.app_users for delete to authenticated using (public.is_admin() and user_id <> auth.uid());

-- Business data: typed key columns for querying, full record in doc.
create table public.companies (id text primary key, doc jsonb not null, updated_at timestamptz not null default now(), updated_by uuid default auth.uid());
create table public.projects (id text primary key, company_id text, doc jsonb not null, updated_at timestamptz not null default now(), updated_by uuid default auth.uid());
create table public.employees (id text primary key, company_id text, project_id text, nic text, name text, doc jsonb not null, updated_at timestamptz not null default now(), updated_by uuid default auth.uid());
create table public.payroll_lines (id text primary key, month text not null, company_id text, project_id text, employee_id text, doc jsonb not null, updated_at timestamptz not null default now(), updated_by uuid default auth.uid());
create table public.import_templates (id text primary key, doc jsonb not null, updated_at timestamptz not null default now(), updated_by uuid default auth.uid());
create table public.app_settings (id text primary key, doc jsonb not null, updated_at timestamptz not null default now(), updated_by uuid default auth.uid());
create table public.audit_log (id bigint generated always as identity primary key, at timestamptz not null default now(), user_id uuid default auth.uid(), tbl text, row_id text, action text);
create index on public.projects(company_id);
create index on public.employees(nic);
create index on public.employees(company_id);
create index on public.payroll_lines(month);
create index on public.payroll_lines(employee_id);
create index on public.payroll_lines(company_id, month);
create index on public.payroll_lines(project_id, month);

do $$ declare t text; begin
  foreach t in array array['companies','projects','employees','payroll_lines','import_templates','app_settings'] loop
    execute format('alter table public.%I enable row level security', t);
    execute format('create policy "approved read" on public.%I for select to authenticated using (public.is_approved())', t);
    execute format('create policy "staff insert" on public.%I for insert to authenticated with check (public.can_write())', t);
    execute format('create policy "staff update" on public.%I for update to authenticated using (public.can_write()) with check (public.can_write())', t);
    execute format('create policy "staff delete" on public.%I for delete to authenticated using (public.can_write())', t);
  end loop; end $$;
alter table public.audit_log enable row level security;
create policy "admins read audit" on public.audit_log for select to authenticated using (public.is_admin());

create or replace function public.log_change() returns trigger language plpgsql security definer set search_path = public as $$
begin
  insert into public.audit_log(tbl, row_id, action) values (TG_TABLE_NAME, coalesce(new.id, old.id), TG_OP);
  if TG_OP = 'DELETE' then return old; end if;
  new.updated_at = now(); new.updated_by = auth.uid();
  return new;
end $$;
do $$ declare t text; begin
  foreach t in array array['companies','projects','employees','payroll_lines','import_templates','app_settings'] loop
    execute format('create trigger audit_%s before insert or update or delete on public.%I for each row execute function public.log_change()', t, t);
  end loop; end $$;

revoke execute on function public.is_approved(), public.can_write(), public.is_admin() from public, anon;
grant execute on function public.is_approved(), public.can_write(), public.is_admin() to authenticated;
revoke execute on function public.handle_new_user(), public.log_change(), public.auto_confirm_owner() from public, anon, authenticated;
revoke execute on function public.set_user_access(uuid, text, boolean) from public, anon;
grant execute on function public.set_user_access(uuid, text, boolean) to authenticated;

-- Private bucket for employee documents
insert into storage.buckets (id, name, public, file_size_limit) values ('employee-docs', 'employee-docs', false, 10485760) on conflict do nothing;
create policy "approved read docs" on storage.objects for select to authenticated using (bucket_id = 'employee-docs' and public.is_approved());
create policy "staff upload docs" on storage.objects for insert to authenticated with check (bucket_id = 'employee-docs' and public.can_write());
create policy "staff delete docs" on storage.objects for delete to authenticated using (bucket_id = 'employee-docs' and public.can_write());
