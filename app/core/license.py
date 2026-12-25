"""Bản quyền: cột plan/pro_until của public.profiles (migration 005), kích hoạt bằng select public.activate_pro(...) trong Supabase.

Ba lớp quyền:
  1. Gói (khách, Free, Pro) quyết định hạn mức (file này + devices.py). Khách chỉ chạy ở trình duyệt.
  2. Vai trò trong dự án quyết định được làm gì với dữ liệu (routers/api.py).
  3. Quản trị hệ thống: chỉ xác định theo ADMIN_EMAILS, không giới hạn.
"""
import os

from fastapi import HTTPException

from .. import db

FREE_PROJECTS = int(os.getenv('FREE_PROJECTS', '2'))
FREE_PAGES = int(os.getenv('FREE_PAGES', '10'))
FREE_EXPORTS = int(os.getenv('FREE_EXPORTS_PER_DAY', '3'))
MEMBER_LIMITS = {'free': int(os.getenv('FREE_MEMBERS', '2')), 'pro': int(os.getenv('PRO_MEMBERS', '20'))}   # mỗi dự án, không tính người tạo
_TODAY = "(now() at time zone 'Asia/Ho_Chi_Minh')::date"


_BASE_COLS = 'id::text AS id, email, name, role, active'
_PRO_COLS = "(plan='pro' AND (pro_until IS NULL OR pro_until>now())) AS pro, pro_until, plan_type"


def profile(uid):
    """Hồ sơ + bản quyền trong 1 truy vấn (None nếu chưa có hồ sơ)."""
    r = db.one(f'SELECT {_BASE_COLS}, {_PRO_COLS} FROM public.profiles WHERE id=%s', (uid,))
    return _norm(r) if r else r


def _norm(r):
    until = r.get('pro_until')
    r.update(pro=bool(r.get('pro')), pro_until=until.isoformat() if until else None, plan_type=r.get('plan_type'))
    return r


def profiles():
    """Mọi hồ sơ theo tên, trong 1 truy vấn (menu Người dùng)."""
    return [_norm(r) for r in db.all_(f'SELECT {_BASE_COLS}, {_PRO_COLS} FROM public.profiles ORDER BY name')]


def limits():
    """Hạn mức các gói để giao diện hiển thị đúng khi đổi biến môi trường (thiết bị: 0 = không giới hạn)."""
    from . import devices
    return {'free_projects': FREE_PROJECTS, 'free_exports': FREE_EXPORTS, 'free_pages': FREE_PAGES, 'free_members': MEMBER_LIMITS['free'],
            'pro_members': MEMBER_LIMITS['pro'], 'free_devices': devices.FREE_DEVICES, 'pro_devices': devices.DEVICE_LIMIT}


def is_pro(user):
    return user['role'] == 'admin' or bool(user.get('pro'))


def check_new_member(actor, project_id, email, now):
    """Hạn mức thành viên tính theo gói của người tạo dự án; quản trị hệ thống không giới hạn. Lời mời đang chờ cũng chiếm chỗ."""
    from .auth import admin_emails
    if actor['role'] == 'admin':
        return
    owner_id = db.one('SELECT created_by FROM public.projects WHERE id=%s', (project_id,))['created_by']
    owner = profile(owner_id)
    if owner and owner['email'].lower() in admin_emails():
        return
    plan = 'pro' if owner and owner.get('pro') else 'free'
    n = db.one('SELECT (SELECT count(*) FROM public.project_members WHERE project_id=%s AND user_id<>%s) '
               '+ (SELECT count(*) FROM public.project_invites WHERE project_id=%s AND email<>%s AND expires_at>%s) AS n',
               (project_id, owner_id, project_id, email, now))['n']
    if n >= MEMBER_LIMITS[plan]:
        more = ' Nâng cấp Pro để thêm người.' if plan == 'free' else ''
        raise HTTPException(402, f'Dự án {"Free" if plan == "free" else "Pro"} chỉ được mời tối đa {MEMBER_LIMITS[plan]} thành viên.{more}')


def check_new_project(user):
    if is_pro(user):
        return
    n = db.one('SELECT count(*) AS n FROM public.projects WHERE created_by=%s AND deleted=0', (user['id'],))['n']
    if n >= FREE_PROJECTS:
        raise HTTPException(402, f'Bản miễn phí chỉ được {FREE_PROJECTS} dự án. Mua bản quyền để không giới hạn.')


def export_slot(user):
    """Giữ 1 lượt xuất/in trong ngày (nguyên tử). max_pages = None là không giới hạn."""
    if is_pro(user):
        return {'max_pages': None, 'left': None}
    row = _count_export(user['id'])
    if not row:
        raise HTTPException(402, f'Bản miễn phí chỉ được xuất/in {FREE_EXPORTS} lần mỗi ngày (đã hết lượt hôm nay).')
    return {'max_pages': FREE_PAGES, 'left': FREE_EXPORTS - row['export_count']}


def _count_export(uid):
    return db.one(f'UPDATE public.profiles SET export_count = CASE WHEN export_on = {_TODAY} THEN export_count + 1 ELSE 1 END, export_on = {_TODAY} '
                 f'WHERE id=%s AND (export_on IS DISTINCT FROM {_TODAY} OR export_count < %s) RETURNING export_count', (uid, FREE_EXPORTS))
