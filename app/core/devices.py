"""Các thiết bị đã đăng nhập của từng người dùng (menu Tài khoản → Các thiết bị của tôi).

Trình duyệt gửi header X-Device-Id (mã ngẫu nhiên tự sinh, lưu trong localStorage). Không lưu IP, chỉ lưu nhãn rút gọn từ User-Agent.
Bảng public.user_devices tự tạo ở lần dùng đầu (hoặc chạy scripts/migrations/003_devices.sql). Mọi lỗi ở đây đều bị bỏ qua để không chặn API chính.
"""
import base64
import json
import logging
import os
import re
import threading
import time

from fastapi import HTTPException, Request

from .. import db
from .auth import background, now_iso

log = logging.getLogger('devices')
IDLE_MIN = 10            # quá số phút này không hoạt động thì coi là "đang nghỉ"
DEVICE_LIMIT = int(os.getenv('DEVICE_LIMIT', '2'))   # Pro: số thiết bị dùng cùng lúc (0 = tắt)
FREE_DEVICES = int(os.getenv('FREE_DEVICES', '1'))   # Free (0 = tắt)
DEVICE_IDLE_MIN = int(os.getenv('DEVICE_IDLE_MIN', '15'))
KEEP = 20                # mỗi người giữ tối đa số thiết bị gần nhất
_ID = re.compile(r'^[A-Za-z0-9_-]{8,64}$')
_ready, _lock, _seen = False, threading.Lock(), {}
_OK_TTL = float(os.getenv('DEVICE_CHECK_TTL', '30'))   # thiết bị vừa được phép thì khỏi truy vấn lại trong ngần này giây
_allowed = {}


def device_id(request: Request):
    # Ưu tiên session_id trong token (Supabase ký, mỗi lần đăng nhập một mã): sửa/chép X-Device-Id không lách được giới hạn.
    # Token đã được xác thực ở current_user trước khi gọi tới đây.
    try:
        part = request.headers.get('authorization', '').split('.')[1]
        sid = str(json.loads(base64.urlsafe_b64decode(part + '=' * (-len(part) % 4))).get('session_id') or '')
        if _ID.match(sid):
            return sid
    except (IndexError, ValueError, AttributeError):
        pass
    d = request.headers.get('x-device-id', '').strip()
    return d if _ID.match(d) else ''


def label(request: Request):
    ua = request.headers.get('user-agent', '')
    os_ = next((n for p, n in [(r'Windows', 'Windows'), (r'Android', 'Android'), (r'iPhone|iPad|iOS', 'iOS'), (r'Mac OS X|Macintosh', 'macOS'), (r'CrOS', 'ChromeOS'), (r'Linux', 'Linux')] if re.search(p, ua)), 'Thiết bị khác')
    br = next((n for p, n in [(r'Edg/', 'Edge'), (r'OPR/|Opera', 'Opera'), (r'Firefox/', 'Firefox'), (r'Chrome/|CriOS/', 'Chrome'), (r'Safari/', 'Safari')] if re.search(p, ua)), 'Trình duyệt')
    return f'{br} · {os_}'


def _ensure():
    global _ready
    if _ready:
        return
    with _lock:
        if _ready:
            return
        db.run('create table if not exists public.user_devices (user_id text not null, device_id text not null, label text not null default \'\', '
               'first_seen text not null, last_seen text not null, primary key (user_id, device_id))')
        db.run('alter table public.user_devices enable row level security')
        _ready = True


def touch(uid, request: Request):
    """Ghi nhận thiết bị đang dùng (tối đa 1 lần/5 phút cho mỗi thiết bị)."""
    did = device_id(request)
    if not did:
        return
    now = time.time()
    if now - _seen.get((uid, did), 0) < 300:
        return
    try:
        _ensure()
        t = now_iso()
        db.run('insert into public.user_devices (user_id, device_id, label, first_seen, last_seen) values (%s,%s,%s,%s,%s) '
               'on conflict (user_id, device_id) do update set last_seen = excluded.last_seen, label = excluded.label', (uid, did, label(request), t, t))
        background(_prune, uid)
        if len(_seen) > 5000:
            _seen.clear()
        _seen[(uid, did)] = now
    except Exception:  # noqa: BLE001
        log.warning('Không ghi nhận được thiết bị', exc_info=True)


def _prune(uid):
    try:
        db.run('delete from public.user_devices where user_id = %s and device_id not in '
               '(select device_id from public.user_devices where user_id = %s order by last_seen desc limit %s)', (uid, uid, KEEP))
    except Exception:  # noqa: BLE001
        log.warning('Không dọn được thiết bị cũ', exc_info=True)


def enforce(uid, request: Request, limit):
    """Trong các thiết bị hoạt động DEVICE_IDLE_MIN phút gần đây, chỉ `limit` thiết bị vào sớm nhất được dùng. Lỗi CSDL => không chặn."""
    from datetime import datetime, timedelta, timezone
    if limit <= 0 or request.url.path.endswith(('/auth/me', '/my-devices', '/my-devices/current')):
        return
    did = device_id(request)
    if did:
        if _allowed.get((uid, did), 0) > time.monotonic():
            return
        try:
            _ensure()
            since = (datetime.now(timezone.utc) - timedelta(minutes=DEVICE_IDLE_MIN)).isoformat(timespec='milliseconds').replace('+00:00', 'Z')
            ids = [r['device_id'] for r in db.all_('select device_id from public.user_devices where user_id = %s and last_seen >= %s order by first_seen', (uid, since))]
        except Exception:  # noqa: BLE001
            log.warning('Không kiểm tra được số thiết bị', exc_info=True)
            return
        if did in ids[:limit]:
            if len(_allowed) > 5000:
                _allowed.clear()
            _allowed[(uid, did)] = time.monotonic() + _OK_TTL
        if did not in ids[limit:]:
            return
    raise HTTPException(403, f'Tài khoản chỉ dùng cùng lúc trên {limit} thiết bị. Ngừng dùng thiết bị khác {DEVICE_IDLE_MIN} phút rồi thử lại.')


def forget(uid, did):
    if not did:
        return
    _ensure()
    db.run('delete from public.user_devices where user_id = %s and device_id = %s', (uid, did))
    _seen.pop((uid, did), None)
    _allowed.pop((uid, did), None)


def listing(uid, current):
    from datetime import datetime, timezone
    try:
        _ensure()
        rows = db.all_('select device_id, label, last_seen from public.user_devices where user_id = %s order by last_seen desc', (uid,))
    except Exception:  # noqa: BLE001
        log.warning('Không đọc được danh sách thiết bị', exc_info=True)
        rows = []
    out, now = [], datetime.now(timezone.utc)
    for r in rows:
        try:
            idle = max(0, int((now - datetime.fromisoformat(r['last_seen'].replace('Z', '+00:00'))).total_seconds()))
        except ValueError:
            idle = 10 ** 9
        out.append({'label': r['label'], 'current': r['device_id'] == current, 'active': idle < IDLE_MIN * 60, 'idle_sec': idle})
    return {'devices': out, 'idle_min': IDLE_MIN}
