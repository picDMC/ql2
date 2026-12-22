-- Bản quyền QLCL (chạy 1 lần trong Supabase → SQL Editor, sau 001_init.sql; chạy lại an toàn).
-- Kích hoạt sau khi nhận chuyển khoản (gói: 1m, 3m, 6m, 1y, biz; hạn tính từ ngày kích hoạt):
--   select public.activate_pro('khach@example.com', 'biz', 'CK 22/12 - 1.990.000đ');
-- Thu hồi:          update public.profiles set plan='free', pro_until=null where email='khach@example.com';
-- Khóa tài khoản:   update public.profiles set active=false where email='khach@example.com';
-- Reset thiết bị:   delete from public.user_devices where user_id = (select id::text from public.profiles where email='khach@example.com');
alter table public.profiles add column if not exists plan text not null default 'free' check (plan in ('free','pro'));
alter table public.profiles add column if not exists pro_until timestamptz;   -- null = không thời hạn
alter table public.profiles add column if not exists plan_type text;
alter table public.profiles add column if not exists note text;
alter table public.profiles add column if not exists export_on date;
alter table public.profiles add column if not exists export_count integer not null default 0;

create or replace function public.activate_pro(p_email text, p_type text, p_note text default null) returns text
language plpgsql as $$
declare iv interval; r public.profiles; until_ timestamptz;
begin
  iv := case p_type when '1m' then interval '1 month' when '3m' then interval '3 months' when '6m' then interval '6 months'
                    when '1y' then interval '1 year' when 'biz' then interval '1 year' end;
  if iv is null then raise exception 'Gói không hợp lệ: % (dùng 1m, 3m, 6m, 1y, biz)', p_type; end if;
  select * into r from public.profiles where lower(email) = lower(p_email);
  if not found then raise exception 'Không thấy tài khoản %', p_email; end if;
  if r.plan = 'pro' and r.pro_until is null then return p_email || ' đã có bản quyền không thời hạn'; end if;
  until_ := now() + iv;   -- tính từ ngày kích hoạt, không cộng dồn: chạy lại lệnh không làm hạn tăng thêm
  update public.profiles set plan='pro', plan_type=p_type, pro_until=until_, note=coalesce(p_note, note) where id = r.id;
  return p_email || ' → Pro ' || p_type || ' đến ' || until_::date;
end $$;
revoke all on function public.activate_pro(text, text, text) from public, anon, authenticated;
