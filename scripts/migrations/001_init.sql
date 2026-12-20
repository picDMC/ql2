-- Hồ sơ chất lượng công trình: bảng dữ liệu + hồ sơ người dùng (Supabase Auth). Chạy 1 lần trong Supabase → SQL Editor (chạy lại nhiều lần vẫn an toàn).
-- Máy chủ (DATABASE_URL, role postgres) bỏ qua RLS; bật RLS không policy để khóa truy cập bằng khóa anon.

create table if not exists public.profiles (
  id uuid primary key references auth.users(id) on delete cascade,
  email text not null,
  name text not null default '',
  role text not null default 'user' check (role in ('admin','user')),   -- admin = quản trị hệ thống (ADMIN_EMAILS ở máy chủ cũng tự thành admin)
  active boolean not null default true,                                 -- false = bị khóa
  created_at timestamptz not null default now()
);
create unique index if not exists profiles_email_key on public.profiles (lower(email));
alter table public.profiles enable row level security;
drop policy if exists "profiles_select_own" on public.profiles;
create policy "profiles_select_own" on public.profiles for select using (auth.uid() = id);
-- Cố ý KHÔNG có policy insert/update/delete: người dùng không tự đổi quyền được.

create or replace function public.handle_new_user() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  insert into public.profiles(id, email, name)
  values (new.id, new.email, coalesce(nullif(new.raw_user_meta_data->>'name',''), split_part(new.email,'@',1)))
  on conflict do nothing;
  return new;
end $$;
drop trigger if exists on_auth_user_created on auth.users;
create trigger on_auth_user_created after insert on auth.users for each row execute function public.handle_new_user();
insert into public.profiles(id, email, name)
  select id, email, coalesce(nullif(raw_user_meta_data->>'name',''), split_part(email,'@',1)) from auth.users on conflict do nothing;   -- người dùng có từ trước

create table if not exists public.projects (
  id text primary key,
  name text not null,
  data text not null,
  created_by text not null,
  created_at text not null,
  updated_at text not null,
  deleted integer not null default 0
);
create table if not exists public.project_members (
  project_id text not null,
  user_id text not null,
  party text not null,
  primary key (project_id, user_id)
);
create table if not exists public.documents (
  id text primary key,
  project_id text not null,
  template_code text not null,
  number text not null default '',
  status text not null default 'nhap',
  data text not null,
  version integer not null default 1,
  created_by text not null,
  updated_by text not null,
  created_at text not null,
  updated_at text not null,
  deleted integer not null default 0
);
create index if not exists idx_documents_project on public.documents (project_id, deleted);
create table if not exists public.audit (
  id text primary key,
  at text not null,
  user_id text,
  action text not null,
  ref text,
  detail text
);
alter table public.projects enable row level security;
alter table public.project_members enable row level security;
alter table public.documents enable row level security;
alter table public.audit enable row level security;
