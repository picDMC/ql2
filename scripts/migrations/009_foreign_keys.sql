-- Khóa ngoại (chạy 1 lần trong Supabase → SQL Editor; chạy lại an toàn).
-- NOT VALID: chỉ kiểm tra dữ liệu ghi mới, không lỗi vì dữ liệu cũ mồ côi.
do $$
declare t text;
begin
  foreach t in array array['project_members','documents','comments','project_invites','project_templates'] loop
    if to_regclass('public.' || t) is not null and not exists (select 1 from pg_constraint where conname = t || '_project_fk') then
      execute format('alter table public.%I add constraint %I foreign key (project_id) references public.projects(id) on delete cascade not valid', t, t || '_project_fk');
    end if;
  end loop;
end $$;
