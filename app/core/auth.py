"""Đăng nhập bằng Supabase Auth; hồ sơ, gói và khóa tài khoản theo bảng public.profiles.

- Trình duyệt đăng nhập trực tiếp với Supabase (supabase-js) và gửi access_token trong header `Authorization: Bearer ...`.
- Máy chủ xác thực token bằng GET {SUPABASE_URL}/auth/v1/user (đúng với mọi kiểu khoá JWT của Supabase, không thêm thư viện), nhớ kết quả 5 phút.
- Quản trị hệ thống CHỈ xác định theo ADMIN_EMAILS (biến môi trường); cột role trong CSDL không cấp quyền.
- Fail-closed: thiếu SUPABASE_URL/SUPABASE_ANON_KEY thì xác thực trả 503.
"""
import hashlib
import json
import logging
import os
import re
import threading
import time
import urllib.error
import urllib.request
import uuid
from concurrent.futures import ThreadPoolExecutor

from fastapi import HTTPException, Request

from .. import db

_TOKEN_TTL = 300
_tok, _lock = {}, threading.Lock()
_CACHE_MAX = 2000
_PROFILE_TTL = float(os.getenv('PROFILE_TTL', '30'))   # nhớ hồ sơ người dùng (giây): bớt 1 lượt CSDL ở mỗi request
_profiles = {}
_audit_pool = ThreadPoolExecutor(max_workers=1, thread_name_prefix='audit')   # ghi nhật ký nền, không bắt người dùng chờ
log = logging.getLogger('auth')


def now_iso():
    from datetime import datetime, timezone
    return datetime.now(timezone.utc).isoformat(timespec='milliseconds').replace('+00:00', 'Z')


def new_id():
    return str(uuid.uuid4())


def _cfg():
    return re.sub(r'/(rest|auth)/v1.*$', '', os.getenv('SUPABASE_URL', '').strip().strip('"\'')).rstrip('/'), ''.join(os.getenv('SUPABASE_ANON_KEY', '').split()).strip('"\'')


def admin_emails():
    return {e.strip().lower() for e in os.getenv('ADMIN_EMAILS', '').replace(';', ',').split(',') if e.strip()}


def _evict(now):
    if len(_tok) <= _CACHE_MAX:
        return
    for k in [k for k, v in _tok.items() if v[0] <= now]:
        del _tok[k]
    if len(_tok) > _CACHE_MAX:
        for k in list(_tok)[:max(1, _CACHE_MAX // 10)]:
            del _tok[k]


def _verify(token):
    """-> (user_id, email, name). Token sai/hết hạn => 401; Supabase không trả lời => 503."""
    key = hashlib.sha256(token.encode()).hexdigest()
    now = time.time()
    with _lock:
        hit = _tok.get(key)
        if hit and hit[0] > now:
            return hit[1], hit[2], hit[3]
    url, anon = _cfg()
    if not (url and anon):
        log.warning('Thiếu SUPABASE_URL/SUPABASE_ANON_KEY: không xác thực được token.')
        raise HTTPException(503, 'Máy chủ chưa cấu hình xác thực tài khoản.')
    req = urllib.request.Request(url + '/auth/v1/user', headers={'apikey': anon, 'Authorization': 'Bearer ' + token,
                                                                 'User-Agent': 'qlcl/1.0', 'Accept': 'application/json'})
    try:
        with urllib.request.urlopen(req, timeout=6) as r:
            u = json.loads(r.read().decode())
    except urllib.error.HTTPError as e:
        body = ''
        try:
            body = e.read().decode('utf-8', 'replace')[:300]
        except Exception:  # noqa: BLE001
            pass
        log.warning(f'Supabase /auth/v1/user -> HTTP {e.code}: {body}')
        low = body.lower()
        if 'apikey' in low or 'api key' in low:
            raise HTTPException(503, 'Máy chủ cấu hình sai SUPABASE_ANON_KEY (phải là khoá anon public của đúng project).')
        if e.code == 401 or 'jwt' in low or 'token' in low:
            raise HTTPException(401, 'Phiên đăng nhập đã hết hạn hoặc thuộc project Supabase khác với máy chủ. Hãy đăng xuất, đăng nhập lại.')
        raise HTTPException(503, f'Không xác thực được tài khoản (Supabase trả HTTP {e.code}), thử lại sau.')
    except Exception as e:  # noqa: BLE001
        log.warning(f'Supabase /auth/v1/user lỗi mạng: {e!r}')
        raise HTTPException(503, 'Không xác thực được tài khoản, thử lại sau.')
    uid, email = u.get('id'), (u.get('email') or '').lower()
    if not uid:
        raise HTTPException(401, 'Phiên đăng nhập không hợp lệ.')
    name = str((u.get('user_metadata') or {}).get('name') or '').strip()
    with _lock:
        _evict(now)
        _tok[key] = (now + _TOKEN_TTL, uid, email, name)
    return uid, email, name


def set_password(uid, password):
    """Đặt mật khẩu qua Supabase Admin API. Khóa service_role chỉ nằm ở máy chủ API, không bao giờ gửi xuống trình duyệt."""
    url = _cfg()[0]
    key = ''.join(os.getenv('SUPABASE_SERVICE_ROLE_KEY', '').split()).strip('"\'')
    if not (url and key):
        raise HTTPException(503, 'Máy chủ chưa cấu hình SUPABASE_SERVICE_ROLE_KEY.')
    headers = {'apikey': key, 'Content-Type': 'application/json', 'User-Agent': 'qlcl/1.0'}
    if key.startswith('eyJ'):   # khóa kiểu JWT cũ cần thêm Authorization; khóa sb_secret_ mới thì không
        headers['Authorization'] = 'Bearer ' + key
    req = urllib.request.Request(f'{url}/auth/v1/admin/users/{uid}', data=json.dumps({'password': password}).encode(), headers=headers, method='PUT')
    try:
        with urllib.request.urlopen(req, timeout=10):
            pass
    except urllib.error.HTTPError as e:
        log.warning(f'Supabase admin users -> HTTP {e.code}')
        raise HTTPException(502, f'Supabase từ chối đổi mật khẩu (HTTP {e.code}). Kiểm tra SUPABASE_SERVICE_ROLE_KEY.')
    except Exception as e:  # noqa: BLE001
        log.warning(f'Supabase admin users lỗi mạng: {e!r}')
        raise HTTPException(503, 'Không kết nối được Supabase, thử lại sau.')


def sign_out_everywhere(uid):
    """Xóa phiên đăng nhập, bộ nhớ token và danh sách thiết bị. Trả False nếu còn phần chưa xóa được."""
    done = True
    for sql in ('DELETE FROM auth.sessions WHERE user_id::text = %s', 'DELETE FROM public.user_devices WHERE user_id = %s'):
        try:
            db.run(sql, (uid,))
        except Exception as e:  # noqa: BLE001
            log.warning(f'sign_out_everywhere: {e!r}')
            done = done and 'user_devices' in sql
    with _lock:
        for k in [k for k, v in _tok.items() if v[1] == uid]:
            del _tok[k]
    return done


def bearer(request: Request):
    auth = request.headers.get('authorization', '')
    return auth[7:].strip() if auth.lower().startswith('bearer ') else ''


def forget_profile(uid):
    """Gọi sau khi đổi quyền/khóa tài khoản để có hiệu lực ngay."""
    _profiles.pop(str(uid).lower(), None)


def ensure_profile(uid, email, name):
    """Hồ sơ người dùng (public.profiles). Thường do trigger tạo khi đăng ký; tự tạo nếu thiếu. role tính theo ADMIN_EMAILS."""
    key = str(uid).lower()
    hit = _profiles.get(key)
    if hit and hit[0] > time.monotonic():
        return dict(hit[1])
    from . import license
    p = license.profile(uid)
    want_admin = email in admin_emails()
    if not p:
        db.run('INSERT INTO public.profiles (id, email, name, role) VALUES (%s,%s,%s,%s) ON CONFLICT (id) DO NOTHING',
               (uid, email, name or email.split('@')[0], 'user'))
        p = license.profile(uid)
    p['role'] = 'admin' if want_admin else 'user'
    if len(_profiles) > _CACHE_MAX:
        _profiles.clear()
    _profiles[key] = (time.monotonic() + _PROFILE_TTL, dict(p))
    return p


def current_user(request: Request):
    """Dependency: người dùng đã đăng nhập (và chưa bị khóa) hoặc 401/403."""
    token = bearer(request)
    if not token or len(token) > 4096:
        raise HTTPException(401, 'Chưa đăng nhập hoặc phiên đã hết hạn.')
    uid, email, name = _verify(token)
    p = ensure_profile(uid, email, name)
    if not p['active']:
        raise HTTPException(403, 'Tài khoản đã bị khóa.')
    from . import devices
    devices.touch(p['id'], request)
    if p['role'] != 'admin':   # quản trị không giới hạn thiết bị
        devices.enforce(p['id'], request, devices.DEVICE_LIMIT if p['pro'] else devices.FREE_DEVICES)
    return p


def token_email(request: Request):
    """Email của phiên đăng nhập, lấy từ Supabase (không lấy từ bảng profiles)."""
    return _verify(bearer(request))[1]


def is_system_admin(request: Request):
    """Email đăng nhập có trong ADMIN_EMAILS (không tính bản Pro)."""
    return _verify(bearer(request))[1] in admin_emails()


def system_admin(request: Request):
    """Dependency: chỉ tài khoản trong ADMIN_EMAILS (quản lý người dùng)."""
    p = current_user(request)
    if not is_system_admin(request):
        raise HTTPException(403, 'Chỉ tài khoản trong ADMIN_EMAILS được quản lý người dùng.')
    return p


def _write_audit(row):
    try:
        db.run('INSERT INTO public.audit (id, at, user_id, action, ref, detail) VALUES (%s,%s,%s,%s,%s,%s)', row)
    except Exception as e:  # noqa: BLE001
        log.warning(f'audit: {e!r}')


def background(fn, *args):
    """Chạy việc phụ ở luồng nền, không bắt người dùng chờ."""
    _audit_pool.submit(fn, *args)


def audit(user_id, action, ref=None, detail=None):
    _audit_pool.submit(_write_audit, (new_id(), now_iso(), user_id, action, ref, json.dumps(detail, ensure_ascii=False) if detail else None))


def flush_audit():
    """Chờ ghi xong nhật ký còn trong hàng đợi (trước khi đóng pool)."""
    _audit_pool.submit(lambda: None).result(timeout=10)
