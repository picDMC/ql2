-- CHỈ DÙNG khi nâng cấp từ bản Node.js cũ (đăng nhập bằng mật khẩu lưu trong bảng public.users).
-- Làm sau khi mỗi người dùng cũ đã đăng ký tài khoản Supabase CÙNG EMAIL (hoặc admin tạo trong Authentication → Users) và chạy 001_init.sql.
-- Đổi id người dùng cũ sang id Supabase, giữ nguyên dự án, thành viên, biên bản. Chạy lại nhiều lần vẫn an toàn. Không có bảng users cũ thì không làm gì.
do $$
declare r record;
begin
  if to_regclass('public.users') is null then return; end if;
  for r in select o.id as old_id, p.id::text as new_id
           from public.users o join public.profiles p on lower(p.email) = lower(o.email) where o.id <> p.id::text loop
    update public.project_members set user_id = r.new_id where user_id = r.old_id;
    update public.projects  set created_by = r.new_id where created_by = r.old_id;
    update public.documents set created_by = r.new_id where created_by = r.old_id;
    update public.documents set updated_by = r.new_id where updated_by = r.old_id;
    update public.audit     set user_id    = r.new_id where user_id    = r.old_id;
    update public.profiles  set role = 'admin' where id::text = r.new_id and exists (select 1 from public.users u where u.id = r.old_id and u.role = 'admin');
  end loop;
end $$;
