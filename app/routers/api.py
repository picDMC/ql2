"""API hồ sơ chất lượng: người dùng, dự án, thành viên, biên bản (không có luồng gửi duyệt: người lập tự điền và in). Đăng nhập bằng Supabase (xem core/auth.py)."""
import base64
import binascii
import hashlib
import json
import logging
import os
import re
import secrets
import time
from datetime import datetime, timedelta, timezone

from fastapi import APIRouter, Body, Depends, HTTPException, Request
from fastapi.responses import JSONResponse, Response
from psycopg.errors import DataError

from .. import db
from ..core import license, mail
from ..core.auth import (
    admin_emails,
    audit,
    background,
    current_user,
    forget_profile,
    is_system_admin,
    new_id,
    now_iso,
    set_password,
    sign_out_everywhere,
    system_admin,
    token_email,
)
from ..core.config import limiter

router = APIRouter(prefix='/api')

with open(os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'bieu-mau-nghiem-thu.json'), encoding='utf-8') as _f:
    CATALOG = json.load(_f)
_CATALOG_JSON = json.dumps(CATALOG, ensure_ascii=False, separators=(',', ':')).encode('utf-8')   # mã hóa 1 lần lúc khởi động
TPL = {t['code']: t for t in CATALOG['templates']}
ORDER = {t['code']: i for i, t in enumerate(CATALOG['templates'])}

PARTIES = ['quan_tri', 'cdt', 'tvqlda', 'tvtk', 'tvgs', 'nttc', 'tn', 'xem']


def err(status, msg, **extra):
    return JSONResponse(status_code=status, content={'error': msg, 'detail': msg, **extra})


def parse(s):
    try:
        return json.loads(s)
    except Exception:  # noqa: BLE001
        return {}


def user_out(u):
    role = 'admin' if u['email'].lower() in admin_emails() else 'user'
    return {'id': u['id'], 'email': u['email'], 'name': u['name'], 'role': role, 'active': bool(u['active']),
            'pro': role == 'admin' or bool(u.get('pro')), 'pro_until': u.get('pro_until'), 'plan_type': u.get('plan_type')}


# ---------- Hệ thống ----------
@router.get('/health')
def health():
    try:
        return {'ok': True, 'database': 'supabase-postgresql', 'name': db.db_ping()}
    except Exception as e:  # noqa: BLE001
        # vẫn trả 200 để Render không khởi động lại liên tục khi CSDL chập chờn; chi tiết lỗi chỉ ghi ở log
        logging.getLogger(__name__).warning('health: %r', e)
        return {'ok': False, 'database': 'unavailable'}


@router.get('/ping')
def ping():
    """Giữ máy chủ thức (không chạm CSDL)."""
    return {'ok': True}


@router.get('/limits')
def plan_limits():
    """Hạn mức công khai của các gói (bảng giá cho khách chưa đăng nhập)."""
    return license.limits()


@router.get('/catalog')
def catalog(_u=Depends(current_user)):
    return Response(_CATALOG_JSON, media_type='application/json')


@router.get('/auth/me')
def me(request: Request, u=Depends(current_user)):
    return {'user': {**user_out(u), 'manage_users': is_system_admin(request), 'limits': license.limits()}}


@router.get('/my-devices')
def my_devices(request: Request, u=Depends(current_user)):
    from ..core import devices
    return JSONResponse(devices.listing(u['id'], devices.device_id(request)), headers={'Cache-Control': 'no-store'})


@router.delete('/my-devices/current')
def device_logout(request: Request, u=Depends(current_user)):
    from ..core import devices
    devices.forget(u['id'], devices.device_id(request))
    return {'ok': True}


@router.post('/my-devices/use-here')
def device_use_here(request: Request, u=Depends(current_user)):
    from ..core import devices
    devices.use_here(u['id'], request)
    return {'ok': True}


@router.post('/export-slot')
def export_slot(u=Depends(current_user)):
    return license.export_slot(u)


# ---------- Người dùng (quản trị) ----------
@router.get('/users')
def users_list(_a=Depends(system_admin)):
    return JSONResponse([user_out(p) for p in license.profiles()])   # 1 truy vấn cho cả danh sách


@router.patch('/users/{uid}')
def users_patch(uid: str, body: dict = Body(...), a=Depends(system_admin)):
    u = db.one('SELECT id::text AS id, name, active FROM public.profiles WHERE id::text = %s', (uid,))
    if not u:
        return err(404, 'Không tìm thấy người dùng.')
    name = (str(body['name']).strip() or u['name']) if body.get('name') is not None else u['name']
    active = bool(body['active']) if body.get('active') is not None else u['active']
    if u['id'] == a['id'] and not active:
        return err(400, 'Không thể tự khóa chính mình.')
    db.run('UPDATE public.profiles SET name=%s, active=%s WHERE id::text=%s', (name, active, uid))
    forget_profile(u['id'])
    audit(a['id'], 'user_update', uid)
    return user_out(license.profile(u['id']))


def _temp_password():
    chars = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789'   # bỏ ký tự dễ nhầm: 0 O 1 l I
    while True:
        p = ''.join(secrets.choice(chars) for _ in range(12))
        if any(c.isdigit() for c in p) and any(c.isalpha() for c in p):
            return p


@router.post('/users/{uid}/temp-password')
@limiter.limit('20/hour')
def users_temp_password(request: Request, uid: str, a=Depends(system_admin)):
    """Chỉ email trong ADMIN_EMAILS. Mật khẩu trả về đúng một lần, không lưu, không ghi nhật ký."""
    u = db.one('SELECT id::text AS id, email FROM public.profiles WHERE id::text = %s', (uid,))
    if not u:
        return err(404, 'Không tìm thấy người dùng.')
    if u['email'].lower() in admin_emails():
        return err(400, 'Tài khoản quản trị tự đổi mật khẩu ở menu Tài khoản hoặc dùng "Quên mật khẩu".')
    password = _temp_password()
    set_password(u['id'], password)
    signed_out = sign_out_everywhere(u['id'])
    forget_profile(u['id'])
    audit(a['id'], 'user_temp_password', u['id'])
    return JSONResponse({'email': u['email'], 'password': password, 'signed_out': signed_out}, headers={'Cache-Control': 'no-store'})


# ---------- Dự án ----------
PROJECT_COLS = ', p.id, p.name, p.data, p.updated_at'
_MEMBER_JOIN = ' LEFT JOIN public.project_members m ON m.project_id = p.id AND m.user_id = %s'


_viewed = {}   # (admin, dự án) -> lần ghi nhật ký gần nhất: tối đa 1 lần/giờ


def _log_admin_view(user, project_id):
    key, now = (user['id'], project_id), time.monotonic()
    if now - _viewed.get(key, -3600) >= 3600:
        if len(_viewed) > 5000:
            _viewed.clear()
        _viewed[key] = now
        audit(user['id'], 'admin_view', project_id)


def _allow(user, project_id, row, need=None):
    """Quyền theo vai trò trong dự án, từ dòng (created_by, my_party). need: 'edit' = quản trị dự án; 'owner' = người tạo (xóa dự án)."""
    owner = row['created_by'] == user['id']
    if user['role'] == 'admin':
        if not owner and not row['my_party']:   # xem dự án người khác
            _log_admin_view(user, project_id)
        return 'quan_tri'
    party = 'quan_tri' if owner else row['my_party']
    if not party:
        raise HTTPException(403, 'Bạn chưa được thêm vào dự án này.')
    if need == 'owner' and not owner:
        raise HTTPException(403, 'Chỉ người tạo dự án được xóa dự án.')
    if need == 'edit' and party != 'quan_tri':
        raise HTTPException(403, 'Chỉ quản trị dự án được sửa hồ sơ. Bạn chỉ được xem (CĐT, TVQLDA, TVGS được bình luận).')
    return party


def access(user, project_id, need=None, cols=''):
    """Kiểm tra quyền và lấy luôn cột của dự án trong 1 truy vấn. `cols` chỉ nhận hằng số trong mã. -> (party, row)"""
    row = db.one('SELECT p.created_by, m.party AS my_party' + cols + ' FROM public.projects p' + _MEMBER_JOIN
                 + ' WHERE p.id = %s AND p.deleted = 0', (user['id'], project_id))
    if not row:
        raise HTTPException(404, 'Không tìm thấy dự án.')
    return _allow(user, project_id, row, need), row


def guard(user, project_id, need=None):
    return access(user, project_id, need)[0]


def project_out(p, party):
    return {'id': p['id'], 'name': p['name'], 'data': parse(p['data']), 'updated_at': p['updated_at'], 'party': party}


def _raw_json(out, key, raw):
    """Ghép chuỗi JSON lấy thẳng từ CSDL vào phản hồi: bảng tính lớn khỏi phải phân tích rồi mã hóa lại."""
    head = json.dumps(out, ensure_ascii=False, separators=(',', ':'))
    return Response(f'{head[:-1]},{json.dumps(key)}:{raw or "{}"}}}'.encode('utf-8'), media_type='application/json')


@router.get('/projects')
def projects_list(u=Depends(current_user)):
    if u['role'] == 'admin':
        rows = db.all_("SELECT p.id, p.name, '{}' AS data, p.updated_at, 'quan_tri' AS party, p.created_by FROM public.projects p WHERE p.deleted = 0 ORDER BY p.updated_at DESC")
    else:
        rows = db.all_("SELECT p.id, p.name, '{}' AS data, p.updated_at, m.party AS party, p.created_by FROM public.projects p JOIN public.project_members m ON m.project_id = p.id "
                       'WHERE p.deleted = 0 AND m.user_id = %s ORDER BY p.updated_at DESC', (u['id'],))
    return JSONResponse([{**project_out(p, p['party']), 'can_edit': u['role'] == 'admin' or p['created_by'] == u['id'] or p['party'] == 'quan_tri',
                          'owned': p['created_by'] == u['id']} for p in rows])


@router.post('/projects')
def projects_create(body: dict = Body(...), u=Depends(current_user)):
    name = str(body.get('name') or '').strip()
    if not name:
        return err(400, 'Nhập tên dự án.')
    pid, t = new_id(), now_iso()
    raw = json.dumps(body.get('data') or {}, ensure_ascii=False)
    with db.tx() as c:   # khóa theo người dùng: 2 request đồng thời không vượt được hạn mức
        c.execute('SELECT pg_advisory_xact_lock(hashtext(%s))', (u['id'],))
        license.check_new_project(u)
        c.execute('INSERT INTO public.projects (id,name,data,created_by,created_at,updated_at) VALUES (%s,%s,%s,%s,%s,%s)', (pid, name, raw, u['id'], t, t))
        c.execute('INSERT INTO public.project_members (project_id,user_id,party) VALUES (%s,%s,%s)', (pid, u['id'], 'quan_tri'))
    audit(u['id'], 'project_create', pid)
    return {**project_out({'id': pid, 'name': name, 'data': raw, 'updated_at': t}, 'quan_tri'), 'can_edit': True, 'can_delete': True}


@router.get('/projects/{pid}')
def projects_get(pid: str, u=Depends(current_user)):
    party, p = access(u, pid, cols=PROJECT_COLS)
    return _raw_json({'id': p['id'], 'name': p['name'], 'updated_at': p['updated_at'], 'party': party, 'can_edit': party == 'quan_tri',
                      'can_delete': u['role'] == 'admin' or p['created_by'] == u['id']}, 'data', p['data'])


@router.put('/projects/{pid}')
def projects_update(pid: str, body: dict = Body(...), u=Depends(current_user)):
    party, cur = access(u, pid, 'edit', ', p.data')
    name = str(body.get('name') or '').strip()
    if not name:
        return err(400, 'Nhập tên dự án.')
    data = body.get('data') or {}
    if not isinstance(data, dict):
        return err(400, 'Dữ liệu dự án không hợp lệ.')
    data = dict(data)
    old = parse(cur['data'])
    ver = old.get('_iv', 0)         # phiên bản thông tin dự án (bảng tính có phiên bản riêng)
    conflict = 'Thông tin dự án vừa được người khác sửa. Tải lại trang để xem bản mới nhất.'
    if body.get('version') != ver:
        return err(409, conflict)
    data['_iv'] = ver + 1
    data.pop('bang', None)          # bảng tính chỉ lưu qua /sheets, không để bản cũ ở trình duyệt ghi đè
    if 'bang' in old:
        data['bang'] = old['bang']
    lite = body.get('lite') is True   # tự lưu ở sheet Thông tin: chỉ cần số phiên bản, không trả lại cả bảng tính
    row = db.one('UPDATE public.projects SET name=%s, data=%s, updated_at=%s WHERE id=%s AND md5(data)=%s RETURNING id, name, updated_at' + ('' if lite else ', data'),
                 (name, json.dumps(data, ensure_ascii=False), now_iso(), pid, hashlib.md5(cur['data'].encode('utf-8'), usedforsecurity=False).hexdigest()))
    if not row:
        return err(409, conflict)
    audit(u['id'], 'project_update', pid)
    if lite:
        return {'id': pid, 'updated_at': row['updated_at'], 'data': {'_iv': data['_iv']}}
    return JSONResponse({**project_out(row, party), 'can_edit': True})


# Lưu bảng tính: chỉ lấy phần ngoài bảng + số phiên bản, không tải cả bảng cũ về máy chủ mỗi lần tự lưu
_SHEET_COLS = (", (SELECT json_object_agg(x.key, x.value) FROM json_each(p.data::json) x WHERE x.key <> 'bang')::text AS rest, "
               "(p.data::json #> '{bang,v}')::text AS ver, md5(p.data) AS hash")


@router.put('/projects/{pid}/sheets')
def sheets_save(pid: str, body: dict = Body(...), u=Depends(current_user)):
    """Lưu bảng tính (Tiến độ, Vật liệu, Thiết lập): chỉ quản trị dự án được sửa; kiểm tra phiên bản."""
    try:
        cur = access(u, pid, 'edit', _SHEET_COLS)[1]
        data, ver, digest = parse(cur['rest']), parse(cur['ver']) or 0, cur['hash']
    except DataError:   # dữ liệu có ký tự mà hàm JSON của PostgreSQL không nhận (vd. \u0000 dán từ file cũ): đọc cả khối như trước
        raw = access(u, pid, 'edit', ', p.data')[1]['data']
        data, digest = parse(raw), hashlib.md5(raw.encode('utf-8'), usedforsecurity=False).hexdigest()
        ver = (data.get('bang') or {}).get('v', 0)
    bang = body.get('bang')
    if not isinstance(bang, dict):
        return err(400, 'Thiếu dữ liệu bảng tính.')
    conflict = 'Bảng tính vừa được người khác sửa. Tải lại trang để xem bản mới nhất.'
    if body.get('version') != ver:
        return err(409, conflict)
    data['bang'] = {**bang, 'v': ver + 1}
    # so bằng md5 (CSDL tính): không phải chuyển dữ liệu cũ qua lại
    if not db.run('UPDATE public.projects SET data=%s, updated_at=%s WHERE id=%s AND md5(data)=%s',
                  (json.dumps(data, ensure_ascii=False), now_iso(), pid, digest)):
        return err(409, conflict)
    return {'version': ver + 1}


@router.delete('/projects/{pid}')
def projects_delete(pid: str, u=Depends(current_user)):
    guard(u, pid, 'owner')
    db.run('UPDATE public.projects SET deleted = 1, updated_at = %s WHERE id = %s', (now_iso(), pid))
    audit(u['id'], 'project_delete', pid)
    return {'ok': True}


def _is_creator(pid, user_id):
    return db.one('SELECT id FROM public.projects WHERE id = %s AND created_by = %s', (pid, user_id)) is not None


def _is_member(pid, user_id):
    return db.one('SELECT user_id FROM public.project_members WHERE project_id = %s AND user_id = %s', (pid, user_id)) is not None


@router.get('/projects/{pid}/members')
def members_list(pid: str, u=Depends(current_user)):
    guard(u, pid)
    return db.all_('SELECT p.id::text AS id, p.name, p.email, m.party, pr.created_by = m.user_id AS is_owner FROM public.project_members m '
                   'JOIN public.profiles p ON p.id::text = m.user_id JOIN public.projects pr ON pr.id = m.project_id '
                   'WHERE m.project_id = %s ORDER BY p.name', (pid,))


def _set_member(pid, user_id, party):
    db.run('INSERT INTO public.project_members (project_id,user_id,party) VALUES (%s,%s,%s) '
           'ON CONFLICT (project_id,user_id) DO UPDATE SET party = excluded.party', (pid, user_id, party))


INVITE_DAYS = 7


def _later(days):
    return (datetime.now(timezone.utc) + timedelta(days=days)).isoformat(timespec='milliseconds').replace('+00:00', 'Z')


_EMAIL = re.compile(r'^[^@\s]{1,64}@[^@\s]+\.[^@\s]+$')


@router.post('/projects/{pid}/members')
@limiter.limit('30/hour')
def members_add(request: Request, pid: str, body: dict = Body(...), u=Depends(current_user)):
    """Mời theo email. Không tra bảng tài khoản nên phản hồi giống nhau dù email đã đăng ký hay chưa."""
    guard(u, pid, 'edit')
    email = str(body.get('email') or '').strip().lower()
    if len(email) > 254 or not _EMAIL.match(email):
        return err(400, 'Email không hợp lệ.')
    party = str(body.get('party') or 'nttc')
    if party not in PARTIES:
        return err(400, 'Vai trò không hợp lệ.')
    m = db.one('SELECT m.user_id FROM public.project_members m JOIN public.profiles p ON p.id::text = m.user_id '
               'WHERE m.project_id = %s AND lower(p.email) = %s', (pid, email))
    if m:   # đã là thành viên (danh sách thành viên đã hiện email này): chỉ đổi vai trò
        if _is_creator(pid, m['user_id']):
            return err(400, 'Người tạo dự án luôn là quản trị dự án.')
        _set_member(pid, m['user_id'], party)
        return {'ok': True, 'message': 'Đã đổi vai trò.'}
    now = now_iso()
    license.check_new_member(u, pid, email, now)
    db.run('INSERT INTO public.project_invites (id,project_id,email,party,invited_by,created_at,expires_at) VALUES (%s,%s,%s,%s,%s,%s,%s) '
           'ON CONFLICT (project_id,email) DO UPDATE SET party = excluded.party, invited_by = excluded.invited_by, '
           'created_at = excluded.created_at, expires_at = excluded.expires_at', (new_id(), pid, email, party, u['id'], now, _later(INVITE_DAYS)))
    name = db.one('SELECT name FROM public.projects WHERE id = %s', (pid,))['name']
    background(mail.send, email, 'Lời mời tham gia dự án hồ sơ chất lượng',
               f'{u["name"]} mời bạn tham gia dự án "{name}".\n\nMở {mail.app_url()} rồi đăng nhập (hoặc đăng ký) bằng đúng email {email} '
               f'để chấp nhận. Lời mời có hạn {INVITE_DAYS} ngày. Nếu bạn không quen người gửi, hãy bỏ qua thư này.')
    audit(u['id'], 'invite_create', pid)
    return {'ok': True, 'link': mail.app_url(), 'emailed': mail.configured(),
            'message': 'Đã tạo lời mời. Người nhận đăng nhập bằng đúng email này để chấp nhận.'}


@router.get('/projects/{pid}/invites')
def project_invites(pid: str, u=Depends(current_user)):
    guard(u, pid, 'edit')
    return db.all_('SELECT id, email, party, expires_at FROM public.project_invites WHERE project_id = %s AND expires_at > %s ORDER BY created_at',
                   (pid, now_iso()))


@router.get('/invites')
def my_invites(request: Request, u=Depends(current_user)):
    return db.all_('SELECT i.id, i.party, i.expires_at, p.name AS project_name, f.name AS invited_by_name FROM public.project_invites i '
                   'JOIN public.projects p ON p.id = i.project_id AND p.deleted = 0 LEFT JOIN public.profiles f ON f.id::text = i.invited_by '
                   'WHERE i.email = %s AND i.expires_at > %s ORDER BY i.created_at', (token_email(request), now_iso()))


@router.post('/invites/{iid}/accept')
def invite_accept(iid: str, request: Request, u=Depends(current_user)):
    # xóa lời mời và thêm thành viên trong 1 giao dịch: lỗi giữa chừng thì lời mời vẫn còn
    with db.tx() as c:
        i = c.execute('DELETE FROM public.project_invites i USING public.projects p WHERE i.id = %s AND i.email = %s AND i.expires_at > %s '
                      'AND p.id = i.project_id AND p.deleted = 0 RETURNING i.project_id, i.party', (iid, token_email(request), now_iso())).fetchone()
        if i:
            c.execute('INSERT INTO public.project_members (project_id,user_id,party) VALUES (%s,%s,%s) ON CONFLICT (project_id,user_id) DO NOTHING',
                      (i['project_id'], u['id'], i['party']))
    if not i:
        return err(404, 'Lời mời không tồn tại hoặc đã hết hạn.')
    audit(u['id'], 'invite_accept', i['project_id'])
    return {'ok': True, 'project_id': i['project_id']}


@router.delete('/invites/{iid}')
def invite_delete(iid: str, request: Request, u=Depends(current_user)):
    """Người được mời từ chối, hoặc quản trị dự án thu hồi."""
    i = db.one('SELECT project_id, email FROM public.project_invites WHERE id = %s', (iid,))
    if not i:
        return err(404, 'Không tìm thấy lời mời.')
    if i['email'] != token_email(request):
        guard(u, i['project_id'], 'edit')
    db.run('DELETE FROM public.project_invites WHERE id = %s', (iid,))
    return {'ok': True}


@router.put('/projects/{pid}/members/{user_id}')
def members_set(pid: str, user_id: str, body: dict = Body(...), u=Depends(current_user)):
    guard(u, pid, 'edit')
    party = str(body.get('party') or '')
    if party not in PARTIES:
        return err(400, 'Vai trò không hợp lệ.')
    if _is_creator(pid, user_id):
        return err(400, 'Không đổi được vai trò của người tạo dự án.')
    if not _is_member(pid, user_id):   # thêm mới phải qua POST để kiểm tra hạn mức
        return err(404, 'Người này chưa là thành viên dự án.')
    _set_member(pid, user_id, party)
    return {'ok': True}


@router.delete('/projects/{pid}/members/{user_id}')
def members_delete(pid: str, user_id: str, u=Depends(current_user)):
    guard(u, pid, 'edit')
    if _is_creator(pid, user_id):
        return err(400, 'Không gỡ được người tạo dự án.')
    db.run('DELETE FROM public.project_members WHERE project_id = %s AND user_id = %s', (pid, user_id))
    return {'ok': True}


# ---------- Biên bản ----------
def doc_out(d, full=False):
    data = parse(d['data'])
    f = data.get('f') or {}
    label = ('Cọc ' + f['doi_tuong_coc_so']) if f.get('doi_tuong_coc_so') else ('Cọc ' + f['so_hieu_coc']) if f.get('so_hieu_coc') else (
        f.get('cong_viec_nghiem_thu') or f.get('doi_tuong_nghiem_thu') or f.get('ten_cong_viec') or f.get('ten_vat_lieu') or f.get('doi_tuong_lay_mau') or '')
    o = {'id': d['id'], 'project_id': d['project_id'], 'template_code': d['template_code'], 'number': d['number'],
         'version': d['version'], 'updated_at': d['updated_at'], 'created_at': d['created_at'], 'updated_by_name': d.get('updated_by_name'), 'label': label}
    if full:
        o['data'] = data
    return o


_DOC_FROM = ' FROM public.documents d LEFT JOIN public.profiles u ON u.id::text = d.updated_by'
DOC_SELECT = 'SELECT d.*, u.name AS updated_by_name' + _DOC_FROM
# Danh sách chỉ cần nhóm "f" để đặt nhãn: không tải bảng, thành phần... của từng biên bản
DOC_LIST = ('SELECT d.id, d.project_id, d.template_code, d.number, d.version, d.updated_at, d.created_at, u.name AS updated_by_name, '
            "json_build_object('f', d.data::json -> 'f')::text AS data" + _DOC_FROM)


@router.get('/projects/{pid}/documents')
def docs_list(pid: str, u=Depends(current_user)):
    guard(u, pid)
    where = ' WHERE d.project_id = %s AND d.deleted = 0 ORDER BY d.created_at'
    try:
        rows = db.all_(DOC_LIST + where, (pid,))
    except DataError:   # xem sheets_save
        rows = db.all_(DOC_SELECT + where, (pid,))
    # trả JSONResponse thẳng: dữ liệu đã là kiểu JSON, khỏi để FastAPI duyệt lại từng phần tử
    return JSONResponse([doc_out(d) for d in rows])


def _nat(s):
    return [(0, int(x), '') if x.isdigit() else (1, 0, x.lower()) for x in re.findall(r'\d+|\D+', str(s))]


def _print_rows(pid, q):
    codes = q['templates'].split(',') if q.get('templates') else None
    sql, args = DOC_SELECT + ' WHERE d.project_id = %s AND d.deleted = 0', [pid]
    if codes:
        sql, args = sql + ' AND d.template_code = ANY(%s)', args + [codes]
    if q.get('from'):
        sql, args = sql + ' AND d.updated_at COLLATE "C" >= %s', args + [q['from']]
    if q.get('to'):
        sql, args = sql + ' AND d.updated_at COLLATE "C" <= %s', args + [q['to'] + 'T23:59:59.999Z']
    rows = db.all_(sql, args)
    rows.sort(key=lambda d: (ORDER.get(d['template_code'], -1), _nat(d['number']), _nat(d['created_at'])))
    return rows


@router.get('/projects/{pid}/print')
def docs_print_list(pid: str, request: Request, u=Depends(current_user)):
    """Gom biên bản để xem trước: Free chỉ nhận danh sách (không có nội dung)."""
    guard(u, pid)
    full = license.is_pro(u)
    return JSONResponse([doc_out(d, full) for d in _print_rows(pid, request.query_params)])


@router.post('/projects/{pid}/print')
def docs_print(pid: str, request: Request, u=Depends(current_user)):
    """Nội dung để in/xuất hàng loạt: trừ 1 lượt và cắt theo gói ngay tại máy chủ."""
    guard(u, pid)
    rows = _print_rows(pid, request.query_params)
    if not rows:
        return {'docs': [], 'total': 0, 'max_pages': None, 'left': None}
    slot = license.export_slot(u)
    return JSONResponse({**slot, 'total': len(rows), 'docs': [doc_out(d, True) for d in rows[:slot['max_pages']]]})


@router.post('/projects/{pid}/export')
def project_export(pid: str, u=Depends(current_user)):
    guard(u, pid)
    p = db.one('SELECT * FROM public.projects WHERE id = %s', (pid,))
    rows = db.all_(DOC_SELECT + ' WHERE d.project_id = %s AND d.deleted = 0 ORDER BY d.created_at', (pid,))
    slot = license.export_slot(u)
    kept = rows[:slot['max_pages']]
    return JSONResponse({**slot, 'exported_at': now_iso(), 'total_documents': len(rows), 'truncated': len(kept) < len(rows),
                         'project': {'id': p['id'], 'name': p['name'], 'data': parse(p['data'])}, 'documents': [doc_out(d, True) for d in kept]})


@router.post('/projects/{pid}/documents')
def docs_create(pid: str, body: dict = Body(...), u=Depends(current_user)):
    guard(u, pid, 'edit')
    tpl = TPL.get(body.get('template_code'))
    if not tpl or tpl.get('kind') == 'chi_muc_danh_muc':
        return err(400, 'Biểu mẫu không hợp lệ hoặc chưa có thân biểu.')
    did, t = new_id(), now_iso()
    number, raw = str(body.get('number') or '')[:80], json.dumps(body.get('data') or {}, ensure_ascii=False)
    db.run('INSERT INTO public.documents (id,project_id,template_code,number,status,data,version,created_by,updated_by,created_at,updated_at) '
           'VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)',
           (did, pid, tpl['code'], number, 'nhap', raw, 1, u['id'], u['id'], t, t))
    audit(u['id'], 'doc_create', did, {'template': tpl['code']})
    return doc_out({'id': did, 'project_id': pid, 'template_code': tpl['code'], 'number': number, 'data': raw, 'version': 1,
                    'created_at': t, 'updated_at': t, 'updated_by_name': u['name']}, True)


def check_doc(doc_id, user, need=None):
    """Kiểm tra quyền trên biên bản trong 1 truy vấn, không tải nội dung (dùng khi lưu/xóa)."""
    d = db.one('SELECT d.id, p.id AS project_id, p.created_by, m.party AS my_party FROM public.documents d '
               'LEFT JOIN public.projects p ON p.id = d.project_id AND p.deleted = 0' + _MEMBER_JOIN
               + ' WHERE d.id = %s AND d.deleted = 0', (user['id'], doc_id))
    if not d:
        raise HTTPException(404, 'Không tìm thấy biên bản.')
    if not d['project_id']:
        raise HTTPException(404, 'Không tìm thấy dự án.')
    _allow(user, d['project_id'], d, need)
    return d


@router.get('/documents/{did}')
def docs_get(did: str, include: str = '', u=Depends(current_user)):
    d = db.one(DOC_SELECT + ' WHERE d.id = %s AND d.deleted = 0', (did,))
    if not d:
        raise HTTPException(404, 'Không tìm thấy biên bản.')
    with_project = include == 'project'   # trình soạn lấy luôn dự án, bớt 1 lượt gọi
    party, p = access(u, d['project_id'], cols=PROJECT_COLS if with_project else '')
    out = {**doc_out(d, True), 'party': party}
    if with_project:
        out['project'] = {**project_out(p, party), 'can_edit': party == 'quan_tri'}
    return JSONResponse(out)


@router.put('/documents/{did}')
def docs_save(did: str, body: dict = Body(...), u=Depends(current_user)):
    """Lưu tự động: kiểm tra phiên bản để không ghi đè nhầm bản của người khác."""
    d = check_doc(did, u, 'edit')
    try:
        ver = int(body.get('version'))
    except (TypeError, ValueError):
        return err(400, 'Thiếu số phiên bản.')
    data = body.get('data')
    if not isinstance(data, dict):
        return err(400, 'Thiếu dữ liệu biên bản.')
    t = now_iso()
    n = db.run('UPDATE public.documents SET number=%s, data=%s, version=version+1, updated_by=%s, updated_at=%s WHERE id=%s AND version=%s',
               (str(body.get('number') or '')[:80], json.dumps(data, ensure_ascii=False), u['id'], t, d['id'], ver))
    if not n:
        cur = db.one(DOC_SELECT + ' WHERE d.id = %s', (d['id'],))
        return err(409, 'Biên bản vừa được người khác sửa. Tải lại để xem bản mới nhất.', current=doc_out(cur, True))
    return {'version': ver + 1, 'updated_at': t}


@router.delete('/documents/{did}')
def docs_delete(did: str, u=Depends(current_user)):
    d = check_doc(did, u, 'edit')
    db.run('UPDATE public.documents SET deleted = 1, updated_at = %s WHERE id = %s', (now_iso(), d['id']))
    audit(u['id'], 'doc_delete', d['id'])
    return {'ok': True}


# ---------- Bình luận ----------
COMMENT_PARTIES = ('quan_tri', 'cdt', 'tvqlda', 'tvgs')   # quan_tri ở đây: admin hệ thống / quản trị dự án


# ---------- Mẫu Word riêng của dự án ----------
MAX_TEMPLATE = 2_000_000
EXTRA_TEMPLATES = {'MAU-BBHT', 'MAU-BBXLHT', 'MAU-NKTC'}   # sheet biên bản chưa có biểu mẫu sẵn


@router.get('/projects/{pid}/templates')
def templates_list(pid: str, u=Depends(current_user)):
    guard(u, pid)
    return db.all_('SELECT code, name FROM public.project_templates WHERE project_id = %s ORDER BY code', (pid,))


@router.get('/projects/{pid}/templates/{code}')
def templates_get(pid: str, code: str, u=Depends(current_user)):
    guard(u, pid)
    row = db.one('SELECT code, name, content FROM public.project_templates WHERE project_id = %s AND code = %s', (pid, code))
    return row or err(404, 'Chưa có mẫu.')


@router.put('/projects/{pid}/templates/{code}')
def templates_put(pid: str, code: str, body: dict = Body(...), u=Depends(current_user)):
    guard(u, pid, 'edit')
    if code not in TPL and code not in EXTRA_TEMPLATES:
        return err(400, 'Biểu mẫu không hợp lệ.')
    content = str(body.get('content') or '')
    if len(content) > MAX_TEMPLATE * 4 // 3 + 4:
        return err(413, 'File mẫu tối đa 2 MB.')
    try:
        raw = base64.b64decode(content, validate=True)
    except (binascii.Error, ValueError):
        raw = b''
    if not raw.startswith(b'PK'):
        return err(400, 'File không phải .docx hợp lệ.')
    db.run('INSERT INTO public.project_templates (project_id,code,name,content,updated_at) VALUES (%s,%s,%s,%s,%s) '
           'ON CONFLICT (project_id,code) DO UPDATE SET name = excluded.name, content = excluded.content, updated_at = excluded.updated_at',
           (pid, code, str(body.get('name') or 'mau.docx')[:200], content, now_iso()))
    audit(u['id'], 'template_save', pid)
    return {'ok': True}


@router.delete('/projects/{pid}/templates/{code}')
def templates_delete(pid: str, code: str, u=Depends(current_user)):
    guard(u, pid, 'edit')
    db.run('DELETE FROM public.project_templates WHERE project_id = %s AND code = %s', (pid, code))
    audit(u['id'], 'template_delete', pid)
    return {'ok': True}


def _doc_in_project(pid, did):
    return not did or db.one('SELECT id FROM public.documents WHERE id = %s AND project_id = %s AND deleted = 0', (did, pid))


@router.get('/projects/{pid}/comments')
def comments_list(pid: str, document_id: str = '', u=Depends(current_user)):
    party = guard(u, pid)
    sql = ('SELECT c.id, c.document_id, c.party, c.body, c.created_at, u.name, d.template_code, d.number FROM public.comments c '
           'LEFT JOIN public.profiles u ON u.id::text = c.user_id LEFT JOIN public.documents d ON d.id = c.document_id '
           "WHERE c.project_id = %s AND (c.document_id = '' OR d.deleted = 0)")
    args = [pid]
    if document_id:
        sql += ' AND c.document_id = %s'
        args.append(document_id)
    return {'items': db.all_(sql + ' ORDER BY c.created_at', args), 'can_comment': party in COMMENT_PARTIES}


@router.post('/projects/{pid}/comments')
def comments_add(pid: str, body: dict = Body(...), u=Depends(current_user)):
    party = guard(u, pid)
    if party not in COMMENT_PARTIES:
        return err(403, 'Vai trò của bạn chỉ được xem, không được bình luận.')
    text = str(body.get('body') or '').strip()
    if not text or len(text) > 2000:
        return err(400, 'Nhập nội dung bình luận (tối đa 2000 ký tự).')
    did = str(body.get('document_id') or '')
    if not _doc_in_project(pid, did):
        return err(404, 'Không tìm thấy biên bản.')
    db.run('INSERT INTO public.comments (id,project_id,document_id,user_id,party,body,created_at) VALUES (%s,%s,%s,%s,%s,%s,%s)',
           (new_id(), pid, did, u['id'], party, text, now_iso()))
    return {'ok': True}
