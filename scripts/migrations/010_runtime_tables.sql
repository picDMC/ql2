-- Các bảng/cột trước đây máy chủ tự tạo lúc chạy. CHẠY TRONG Supabase → SQL Editor TRƯỚC KHI deploy bản này. Chạy lại an toàn.
alter table public.profiles add column if not exists plan text not null default 'free' check (plan in ('free','pro'));
alter table public.profiles add column if not exists pro_until timestamptz;
alter table public.profiles add column if not exists plan_type text;
alter table public.profiles add column if not exists note text;
alter table public.profiles add column if not exists export_on date;
alter table public.profiles add column if not exists export_count integer not null default 0;

create table if not exists public.user_devices (
  user_id text not null, device_id text not null, label text not null default '', first_seen text not null, last_seen text not null,
  primary key (user_id, device_id));
create table if not exists public.comments (
  id text primary key, project_id text not null, document_id text not null default '', user_id text not null, party text not null,
  body text not null, created_at text not null);
create index if not exists idx_comments_project on public.comments (project_id, document_id);
create table if not exists public.project_invites (
  id text primary key, project_id text not null, email text not null, party text not null, invited_by text not null,
  created_at text not null, expires_at text not null, unique (project_id, email));
create index if not exists idx_project_invites_email on public.project_invites (email, expires_at);
create table if not exists public.project_templates (
  project_id text not null, code text not null, name text not null, content text not null, updated_at text not null,
  primary key (project_id, code));

alter table public.user_devices enable row level security;
alter table public.comments enable row level security;
alter table public.project_invites enable row level security;
alter table public.project_templates enable row level security;

do $$
declare t text;
begin
  foreach t in array array['comments','project_invites','project_templates'] loop
    if not exists (select 1 from pg_constraint where conname = t || '_project_fk') then
      execute format('alter table public.%I add constraint %I foreign key (project_id) references public.projects(id) on delete cascade not valid', t, t || '_project_fk');
    end if;
  end loop;
end $$;
