-- Lời mời tham gia dự án (máy chủ cũng tự tạo bảng này). Chạy lại nhiều lần vẫn an toàn.
create table if not exists public.project_invites (
  id text primary key,
  project_id text not null,
  email text not null,
  party text not null,
  invited_by text not null,
  created_at text not null,
  expires_at text not null,
  unique (project_id, email)
);
alter table public.project_invites enable row level security;   -- không policy: chỉ máy chủ đọc/ghi
-- Xóa quyền admin còn sót trong CSDL: quản trị hệ thống chỉ xác định theo ADMIN_EMAILS.
update public.profiles set role = 'user' where role = 'admin';
