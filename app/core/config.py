"""Cấu hình dùng chung: CORS origin, rate limiter."""
import ipaddress
import os

from fastapi import Request
from fastapi.responses import JSONResponse
from slowapi import Limiter
from slowapi.errors import RateLimitExceeded
from slowapi.util import get_remote_address

# ---- CORS: frontend là Render Static Site riêng; chỉ các web trong FRONTEND_URL (cách nhau dấu phẩy), không dùng regex/ký tự đại diện ----
_frontend_url = os.getenv('FRONTEND_URL', 'https://hscl.io.vn,https://ql2.onrender.com').strip()
ALLOWED_ORIGINS = [x.strip().rstrip('/') for x in _frontend_url.split(',') if x.strip()]
# Domain chạy thật luôn được phép, dù biến FRONTEND_URL trên Render còn thiếu hoặc ghi sai.
ALLOWED_ORIGINS += [o for o in ('https://hscl.io.vn', 'https://www.hscl.io.vn', 'https://ql2.onrender.com') if o not in ALLOWED_ORIGINS]
if os.getenv('ALLOW_LOCAL_ORIGINS', '').strip() == '1':   # chạy thử trên máy
    ALLOWED_ORIGINS += ['http://localhost:8080', 'http://127.0.0.1:8080', 'http://localhost:3000']

# XFF_TRUSTED_HOPS: số lớp proxy tin cậy (tối thiểu 1).
try:
    _XFF_HOPS = max(0, int(os.getenv('XFF_TRUSTED_HOPS', '0') or 0))
except ValueError:
    _XFF_HOPS = 0


def _valid_ip(s):
    try:
        ipaddress.ip_address(s)
        return True
    except ValueError:
        return False


def client_ip(request: Request) -> str:
    # Cloudflare (đứng trước Render) tự ghi đè CF-Connecting-IP. Không có thì lấy phần tử do proxy thêm vào CUỐI
    # X-Forwarded-For; phần tử đầu là do client tự gửi nên giả mạo được.
    cf = request.headers.get('cf-connecting-ip', '').strip()
    if _valid_ip(cf):
        return cf
    parts = [x.strip() for x in request.headers.get('x-forwarded-for', '').split(',') if x.strip()]
    hops = max(1, _XFF_HOPS)
    if len(parts) >= hops and _valid_ip(parts[-hops]):
        return parts[-hops]
    return get_remote_address(request)


# Giới hạn theo IP chỉ nhằm chặn script quét hàng loạt, không chặn người dùng thật (ngưỡng cao).
limiter = Limiter(key_func=client_ip, default_limits=[os.getenv('RATE_LIMIT', '600/minute')])


def rate_limit_handler(request: Request, exc: RateLimitExceeded):
    return JSONResponse(status_code=429, content={'error': 'Bạn đang thao tác quá nhanh, vui lòng thử lại sau vài giây.',
                                                  'detail': 'Bạn đang thao tác quá nhanh, vui lòng thử lại sau vài giây.'})
