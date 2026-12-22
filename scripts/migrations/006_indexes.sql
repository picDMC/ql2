-- Chỉ mục tăng tốc (chạy 1 lần trong Supabase → SQL Editor, sau 001_init.sql; chạy lại an toàn).
create index if not exists idx_project_members_user on public.project_members (user_id, project_id);
create index if not exists idx_projects_owner on public.projects (created_by) where deleted = 0;
create index if not exists idx_projects_updated on public.projects (updated_at desc) where deleted = 0;
