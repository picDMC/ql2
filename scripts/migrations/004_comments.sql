-- Bình luận hồ sơ (máy chủ cũng tự tạo bảng ở lần dùng đầu).
create table if not exists public.comments (
  id text primary key,
  project_id text not null,
  document_id text not null default '',
  user_id text not null,
  party text not null,
  body text not null,
  created_at text not null
);
create index if not exists idx_comments_project on public.comments (project_id, document_id);
alter table public.comments enable row level security;
