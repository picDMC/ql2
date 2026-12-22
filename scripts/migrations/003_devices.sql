-- Các thiết bị của tôi: mỗi trình duyệt đăng nhập được ghi nhận một dòng (không lưu IP).
-- Không bắt buộc chạy: máy chủ tự tạo bảng này ở lần dùng đầu tiên. Chạy lại nhiều lần vẫn an toàn.
create table if not exists public.user_devices (
  user_id text not null,
  device_id text not null,
  label text not null default '',
  first_seen text not null,
  last_seen text not null,
  primary key (user_id, device_id)
);
alter table public.user_devices enable row level security;   -- không policy: chỉ máy chủ (role postgres) đọc/ghi được
