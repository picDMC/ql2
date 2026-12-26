"""API hồ sơ chất lượng: người dùng, dự án, thành viên, biên bản. Đăng nhập bằng Supabase (xem core/auth.py)."""
import json
import os
import re

from fastapi import APIRouter, Body, Depends, HTTPException, Request
from fastapi.responses import JSONResponse

from .. import db
from ..core.auth import admin_user, audit, current_user, new_id, now_iso

router = APIRouter(prefix='/api')

with open(os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'bieu-mau-nghiem-thu.json'), encoding='utf-8') as _f:
    CATALOG = json.load(_f)
TPL = {t['code']: t for t in CATALOG['templates']}

PARTIES = ['quan_tri', 'cdt', 'tvqlda', 'tvtk', 'tvgs', 'nttc', 'tn', 'xem']
APPROVERS = ['quan_tri', 'cdt', 'tvqlda', 'tvgs']
STATUSES = ['nhap', 'cho_duyet', 'da_duyet', 'tu_choi']


def err(status, msg, **extra):
    return JSONResponse(status_code=status, content={'error': msg, 'detail': msg, **extra})


def parse(s):
    try:
        return json.loads(s)
    except Exception:  # noqa: BLE001
        return {}


def user_out(u):
    return {'id': u['id'], 'email': u['email'], 'name': u['name'], 'role': u['role'], 'active': bool(u['active'])}


# ---------- Hệ thống ----------
@router.get('/health')
def health():
    try:
        return {'ok': True, 'database': 'supabase-postgresql', 'name': db.db_ping()}
    except Exception as e:  # noqa: BLE001
        return {'ok': True, 'database': 'unavailable', 'error': str(e)[:200]}


@router.get('/catalog')
def catalog(_u=Depends(current_user)):
    return CATALOG


@router.get('/auth/me')
def me(u=Depends(current_user)):
    return {'user': user_out(u)}


# ---------- Người dùng (quản trị) ----------
@router.get('/users')
def users_list(_a=Depends(admin_user)):
    return [user_out(r) for r in db.all_('SELECT id::text AS id, email, name, role, active FROM public.profiles ORDER BY name')]


@router.patch('/users/{uid}')
def users_patch(uid: str, body: dict = Body(...), a=Depends(admin_user)):
    u = db.one('SELECT id::text AS id, email, name, role, active FROM public.profiles WHERE id::text = %s', (uid,))
    if not u:
        return err(404, 'Không tìm thấy người dùng.')
    name = (str(body['name']).strip() or u['name']) if body.get('name') is not None else u['name']
    role = ('admin' if body['role'] == 'admin' else 'user') if body.get('role') else u['role']
    active = bool(body['active']) if body.get('active') is not None else u['active']
    if u['id'] == a['id'] and (not active or role != 'admin'):
        return err(400, 'Không thể tự khóa hoặc hạ quyền chính mình.')
    db.run('UPDATE public.profiles SET name=%s, role=%s, active=%s WHERE id::text=%s', (name, role, active, uid))
    audit(a['id'], 'user_update', uid)
    return user_out(db.one('SELECT id::text AS id, email, name, role, active FROM public.profiles WHERE id::text = %s', (uid,)))


# ---------- Dự án ----------
def party_of(user, project_id):
    p = db.one('SELECT id FROM public.projects WHERE id = %s AND deleted = 0', (project_id,))
    if not p:
        return False, None
    if user['role'] == 'admin':
        return True, 'quan_tri'
    m = db.one('SELECT party FROM public.project_members WHERE project_id = %s AND user_id = %s', (project_id, user['id']))
    return True, (m['party'] if m else None)


def guard(user, project_id, need=None):
    exists, party = party_of(user, project_id)
    if not exists:
        raise HTTPException(404, 'Không tìm thấy dự án.')
    if not party:
        raise HTTPException(403, 'Bạn chưa được thêm vào dự án này.')
    if need == 'edit' and party == 'xem':
        raise HTTPException(403, 'Vai trò Chỉ xem không được sửa.')
    if need == 'owner' and party != 'quan_tri':
        raise HTTPException(403, 'Chỉ quản trị dự án được làm việc này.')
    return party


def project_out(p, party):
    return {'id': p['id'], 'name': p['name'], 'data': parse(p['data']), 'updated_at': p['updated_at'], 'party': party}


@router.get('/projects')
def projects_list(u=Depends(current_user)):
    if u['role'] == 'admin':
        rows = db.all_("SELECT p.*, 'quan_tri' AS party FROM public.projects p WHERE p.deleted = 0 ORDER BY p.updated_at DESC")
    else:
        rows = db.all_('SELECT p.*, m.party AS party FROM public.projects p JOIN public.project_members m ON m.project_id = p.id '
                       'WHERE p.deleted = 0 AND m.user_id = %s ORDER BY p.updated_at DESC', (u['id'],))
    return [project_out(p, p['party']) for p in rows]


@router.post('/projects')
def projects_create(body: dict = Body(...), u=Depends(current_user)):
    name = str(body.get('name') or '').strip()
    if not name:
        return err(400, 'Nhập tên dự án.')
    pid, t = new_id(), now_iso()
    db.run('INSERT INTO public.projects (id,name,data,created_by,created_at,updated_at) VALUES (%s,%s,%s,%s,%s,%s)',
           (pid, name, json.dumps(body.get('data') or {}, ensure_ascii=False), u['id'], t, t))
    db.run('INSERT INTO public.project_members (project_id,user_id,party) VALUES (%s,%s,%s)', (pid, u['id'], 'quan_tri'))
    audit(u['id'], 'project_create', pid)
    return project_out(db.one('SELECT * FROM public.projects WHERE id = %s', (pid,)), 'quan_tri')


@router.get('/projects/{pid}')
def projects_get(pid: str, u=Depends(current_user)):
    party = guard(u, pid)
    return project_out(db.one('SELECT * FROM public.projects WHERE id = %s', (pid,)), party)


@router.put('/projects/{pid}')
def projects_update(pid: str, body: dict = Body(...), u=Depends(current_user)):
    party = guard(u, pid, 'owner')
    name = str(body.get('name') or '').strip()
    if not name:
        return err(400, 'Nhập tên dự án.')
    db.run('UPDATE public.projects SET name=%s, data=%s, updated_at=%s WHERE id=%s', (name, json.dumps(body.get('data') or {}, ensure_ascii=False), now_iso(), pid))
    audit(u['id'], 'project_update', pid)
    return project_out(db.one('SELECT * FROM public.projects WHERE id = %s', (pid,)), party)


@router.delete('/projects/{pid}')
def projects_delete(pid: str, u=Depends(current_user)):
    guard(u, pid, 'owner')
    db.run('UPDATE public.projects SET deleted = 1, updated_at = %s WHERE id = %s', (now_iso(), pid))
    audit(u['id'], 'project_delete', pid)
    return {'ok': True}


@router.get('/projects/{pid}/members')
def members_list(pid: str, u=Depends(current_user)):
    guard(u, pid)
    return db.all_('SELECT p.id::text AS id, p.name, p.email, m.party FROM public.project_members m JOIN public.profiles p ON p.id::text = m.user_id '
                   'WHERE m.project_id = %s ORDER BY p.name', (pid,))


def _set_member(pid, user_id, party):
    if db.one('SELECT party FROM public.project_members WHERE project_id = %s AND user_id = %s', (pid, user_id)):
        db.run('UPDATE public.project_members SET party = %s WHERE project_id = %s AND user_id = %s', (party, pid, user_id))
    else:
        db.run('INSERT INTO public.project_members (project_id,user_id,party) VALUES (%s,%s,%s)', (pid, user_id, party))


@router.post('/projects/{pid}/members')
def members_add(pid: str, body: dict = Body(...), u=Depends(current_user)):
    guard(u, pid, 'owner')
    m = db.one('SELECT id::text AS id FROM public.profiles WHERE lower(email) = %s AND active', (str(body.get('email') or '').strip().lower(),))
    if not m:
        return err(404, 'Không có tài khoản với email này. Người đó cần đăng ký tài khoản (màn hình đăng nhập) trước.')
    party = str(body.get('party') or 'nttc')
    if party not in PARTIES:
        return err(400, 'Vai trò không hợp lệ.')
    _set_member(pid, m['id'], party)
    return {'ok': True}


@router.put('/projects/{pid}/members/{user_id}')
def members_set(pid: str, user_id: str, body: dict = Body(...), u=Depends(current_user)):
    guard(u, pid, 'owner')
    party = str(body.get('party') or '')
    if party not in PARTIES:
        return err(400, 'Vai trò không hợp lệ.')
    if not db.one('SELECT id FROM public.profiles WHERE id::text = %s', (user_id,)):
        return err(404, 'Không tìm thấy người dùng.')
    _set_member(pid, user_id, party)
    return {'ok': True}


@router.delete('/projects/{pid}/members/{user_id}')
def members_delete(pid: str, user_id: str, u=Depends(current_user)):
    guard(u, pid, 'owner')
    owners = db.all_("SELECT user_id FROM public.project_members WHERE project_id = %s AND party = 'quan_tri'", (pid,))
    if len(owners) == 1 and owners[0]['user_id'] == user_id:
        return err(400, 'Dự án cần ít nhất một quản trị dự án.')
    db.run('DELETE FROM public.project_members WHERE project_id = %s AND user_id = %s', (pid, user_id))
    return {'ok': True}


# ---------- Biên bản ----------
def doc_out(d, full=False):
    data = parse(d['data'])
    f = data.get('f') or {}
    label = ('Cọc ' + f['doi_tuong_coc_so']) if f.get('doi_tuong_coc_so') else ('Cọc ' + f['so_hieu_coc']) if f.get('so_hieu_coc') else (
        f.get('cong_viec_nghiem_thu') or f.get('doi_tuong_nghiem_thu') or f.get('ten_cong_viec') or f.get('ten_vat_lieu') or f.get('doi_tuong_lay_mau') or '')
    o = {'id': d['id'], 'project_id': d['project_id'], 'template_code': d['template_code'], 'number': d['number'], 'status': d['status'],
         'version': d['version'], 'updated_at': d['updated_at'], 'created_at': d['created_at'], 'updated_by_name': d.get('updated_by_name'), 'label': label}
    if full:
        o['data'] = data
    return o


DOC_SELECT = 'SELECT d.*, u.name AS updated_by_name FROM public.documents d LEFT JOIN public.profiles u ON u.id::text = d.updated_by'


@router.get('/projects/{pid}/documents')
def docs_list(pid: str, u=Depends(current_user)):
    guard(u, pid)
    return [doc_out(d) for d in db.all_(DOC_SELECT + ' WHERE d.project_id = %s AND d.deleted = 0 ORDER BY d.created_at', (pid,))]


def _nat(s):
    return [(0, int(x), '') if x.isdigit() else (1, 0, x.lower()) for x in re.findall(r'\d+|\D+', str(s))]


@router.get('/projects/{pid}/print')
def docs_print(pid: str, request: Request, u=Depends(current_user)):
    """Dữ liệu cho in hàng loạt: lọc theo biểu mẫu, trạng thái, khoảng ngày cập nhật."""
    guard(u, pid)
    q = request.query_params
    codes = q['templates'].split(',') if q.get('templates') else None
    sts = q['status'].split(',') if q.get('status') else None
    rows = db.all_(DOC_SELECT + ' WHERE d.project_id = %s AND d.deleted = 0', (pid,))
    if codes:
        rows = [d for d in rows if d['template_code'] in codes]
    if sts:
        rows = [d for d in rows if d['status'] in sts]
    if q.get('from'):
        rows = [d for d in rows if d['updated_at'] >= q['from']]
    if q.get('to'):
        rows = [d for d in rows if d['updated_at'] <= q['to'] + 'T23:59:59.999Z']
    order = [t['code'] for t in CATALOG['templates']]
    rows.sort(key=lambda d: (order.index(d['template_code']) if d['template_code'] in order else -1, _nat(d['number']), _nat(d['created_at'])))
    return [doc_out(d, True) for d in rows]


@router.get('/projects/{pid}/export')
def project_export(pid: str, u=Depends(current_user)):
    guard(u, pid)
    p = db.one('SELECT * FROM public.projects WHERE id = %s', (pid,))
    rows = db.all_(DOC_SELECT + ' WHERE d.project_id = %s AND d.deleted = 0 ORDER BY d.created_at', (pid,))
    t = now_iso()
    out = {'exported_at': t, 'project': {'id': p['id'], 'name': p['name'], 'data': parse(p['data'])}, 'documents': [doc_out(d, True) for d in rows]}
    return JSONResponse(out, headers={'Content-Disposition': f'attachment; filename="sao-luu-{p["id"][:8]}-{t[:10]}.json"'})


@router.post('/projects/{pid}/documents')
def docs_create(pid: str, body: dict = Body(...), u=Depends(current_user)):
    guard(u, pid, 'edit')
    tpl = TPL.get(body.get('template_code'))
    if not tpl or tpl.get('kind') == 'chi_muc_danh_muc':
        return err(400, 'Biểu mẫu không hợp lệ hoặc chưa có thân biểu.')
    did, t = new_id(), now_iso()
    db.run('INSERT INTO public.documents (id,project_id,template_code,number,status,data,version,created_by,updated_by,created_at,updated_at) '
           'VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)',
           (did, pid, tpl['code'], str(body.get('number') or '')[:80], 'nhap', json.dumps(body.get('data') or {}, ensure_ascii=False), 1, u['id'], u['id'], t, t))
    audit(u['id'], 'doc_create', did, {'template': tpl['code']})
    return doc_out(db.one(DOC_SELECT + ' WHERE d.id = %s', (did,)), True)


def load_doc(doc_id, user, need=None):
    d = db.one(DOC_SELECT + ' WHERE d.id = %s AND d.deleted = 0', (doc_id,))
    if not d:
        raise HTTPException(404, 'Không tìm thấy biên bản.')
    return d, guard(user, d['project_id'], need)


@router.get('/documents/{did}')
def docs_get(did: str, u=Depends(current_user)):
    d, party = load_doc(did, u)
    return {**doc_out(d, True), 'party': party}


@router.put('/documents/{did}')
def docs_save(did: str, body: dict = Body(...), u=Depends(current_user)):
    """Lưu tự động: kiểm tra phiên bản để không ghi đè nhầm bản của người khác."""
    d, _party = load_doc(did, u, 'edit')
    if d['status'] == 'da_duyet':
        return err(423, 'Biên bản đã duyệt và bị khóa. Nhờ người duyệt mở lại để sửa.')
    if d['status'] == 'cho_duyet':
        return err(423, 'Biên bản đang chờ duyệt. Chuyển về nháp để sửa.')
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


@router.post('/documents/{did}/status')
def docs_status(did: str, body: dict = Body(...), u=Depends(current_user)):
    """Chuyển trạng thái: nhap -> cho_duyet -> da_duyet | tu_choi ; da_duyet -> nhap (người duyệt mở lại)."""
    d, party = load_doc(did, u, 'edit')
    to, frm = str(body.get('status') or ''), d['status']
    if to not in STATUSES:
        return err(400, 'Trạng thái không hợp lệ.')
    can = party in APPROVERS
    ok = ((frm in ('nhap', 'tu_choi') and to == 'cho_duyet') or (frm == 'cho_duyet' and to == 'nhap')
          or (frm == 'cho_duyet' and to in ('da_duyet', 'tu_choi') and can) or (frm == 'da_duyet' and to == 'nhap' and can))
    if not ok:
        return err(403, 'Bạn không được chuyển từ trạng thái này sang trạng thái đó.')
    if to == 'da_duyet':
        # Quy tắc tuần tự: công đoạn cọc sau chỉ duyệt khi công đoạn liền trước của cùng cọc đã duyệt
        tpl = TPL.get(d['template_code']) or {}
        pile = str((parse(d['data']).get('f') or {}).get('doi_tuong_coc_so') or '').strip()
        for prev in tpl.get('requires_prev') or []:
            rows = db.all_('SELECT data, status FROM public.documents WHERE project_id = %s AND template_code = %s AND deleted = 0', (d['project_id'], prev))
            if not any(x['status'] == 'da_duyet' and str((parse(x['data']).get('f') or {}).get('doi_tuong_coc_so') or '').strip() == pile for x in rows):
                return err(422, f'Chưa có biên bản {TPL[prev]["name"]} đã duyệt cho cọc "{pile or "?"}". Duyệt công đoạn trước rồi quay lại.')
    db.run('UPDATE public.documents SET status=%s, version=version+1, updated_by=%s, updated_at=%s WHERE id=%s', (to, u['id'], now_iso(), d['id']))
    audit(u['id'], 'doc_status', d['id'], {'from': frm, 'to': to, 'comment': body.get('comment') or ''})
    return doc_out(db.one(DOC_SELECT + ' WHERE d.id = %s', (d['id'],)), True)


@router.delete('/documents/{did}')
def docs_delete(did: str, u=Depends(current_user)):
    d, _party = load_doc(did, u, 'edit')
    if d['status'] == 'da_duyet':
        return err(423, 'Biên bản đã duyệt, không xóa được.')
    db.run('UPDATE public.documents SET deleted = 1, updated_at = %s WHERE id = %s', (now_iso(), d['id']))
    audit(u['id'], 'doc_delete', d['id'])
    return {'ok': True}
