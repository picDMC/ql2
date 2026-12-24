-- Chỉ mục tăng tốc (chạy 1 lần trong Supabase → SQL Editor, sau 007_invites.sql; chạy lại an toàn).
-- Các câu JOIN dùng profiles.id::text nên khóa chính kiểu uuid không được dùng: cần chỉ mục theo biểu thức.
create index if not exists idx_profiles_id_text on public.profiles ((id::text));
-- Tra lời mời theo email mỗi lần người dùng đã đăng nhập mở web.
create index if not exists idx_project_invites_email on public.project_invites (email, expires_at);
