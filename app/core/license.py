"""Bản quyền: cột plan/pro_until của public.profiles (migration 005), kích hoạt bằng select public.activate_pro(...) trong Supabase.

Bản miễn phí: tối đa FREE_PROJECTS dự án, FREE_EXPORTS lần xuất/in mỗi ngày (giờ VN), mỗi lần FREE_PAGES trang đầu.
"""
import os

from fastapi import HTTPException
from psycopg.errors import UndefinedColumn

from .. import db

FREE_PROJECTS = int(os.getenv('FREE_PROJECTS', '2'))
FREE_PAGES = int(os.getenv('FREE_PAGES', '10'))
FREE_EXPORTS = int(os.getenv('FREE_EXPORTS_PER_DAY', '3'))
_TODAY = "(now() at time zone 'Asia/Ho_Chi_Minh')::date"


_BASE_COLS = 'id::text AS id, email, name, role, active'
_PRO_COLS = "(plan='pro' AND (pro_until IS NULL OR pro_until>now())) AS pro, pro_until, plan_type"


def profile(uid):
    """Hồ sơ + bản quyền trong 1 truy vấn (None nếu chưa có hồ sơ)."""
    try:
        r = db.one(f'SELECT {_BASE_COLS}, {_PRO_COLS} FROM public.profiles WHERE id=%s', (uid,))
    except UndefinedColumn:   # chưa chạy migration 005: mọi người là bản miễn phí
        r = db.one(f'SELECT {_BASE_COLS} FROM public.profiles WHERE id=%s', (uid,))
    if r:
        until = r.get('pro_until')
        r.update(pro=bool(r.get('pro')), pro_until=until.isoformat() if until else None, plan_type=r.get('plan_type'))
    return r


def is_pro(user):
    return user['role'] == 'admin' or bool(user.get('pro'))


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
    try:
        row = _count_export(user['id'])
    except UndefinedColumn:   # thiếu cột đếm lượt (chưa chạy migration 005): tự thêm rồi đếm lại
        db.run('ALTER TABLE public.profiles ADD COLUMN IF NOT EXISTS export_on date, ADD COLUMN IF NOT EXISTS export_count integer NOT NULL DEFAULT 0')
        row = _count_export(user['id'])
    if not row:
        raise HTTPException(402, f'Bản miễn phí chỉ được xuất/in {FREE_EXPORTS} lần mỗi ngày (đã hết lượt hôm nay).')
    return {'max_pages': FREE_PAGES, 'left': FREE_EXPORTS - row['export_count']}


def _count_export(uid):
    return db.one(f'UPDATE public.profiles SET export_count = CASE WHEN export_on = {_TODAY} THEN export_count + 1 ELSE 1 END, export_on = {_TODAY} '
                 f'WHERE id=%s AND (export_on IS DISTINCT FROM {_TODAY} OR export_count < %s) RETURNING export_count', (uid, FREE_EXPORTS))
