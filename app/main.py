import logging
import os
from contextlib import asynccontextmanager

from fastapi import FastAPI
from fastapi.exceptions import RequestValidationError
from fastapi.middleware.cors import CORSMiddleware
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import JSONResponse
from slowapi.errors import RateLimitExceeded
from slowapi.middleware import SlowAPIMiddleware
from starlette.exceptions import HTTPException as StarletteHTTPException

from .core.auth import flush_audit
from .core.config import ALLOWED_ORIGINS, limiter, rate_limit_handler
from .core.security_headers import SecurityHeadersMiddleware
from .db import close_pool, warm_pool
from .routers import api as api_router


@asynccontextmanager
async def lifespan(_app):
    warm_pool()
    yield
    try:
        flush_audit()
        close_pool()
    except Exception:   # noqa: BLE001
        logging.getLogger(__name__).info('close_pool', exc_info=True)


app = FastAPI(title='Hồ sơ chất lượng API', version='2.0.0', lifespan=lifespan)
app.state.limiter = limiter
app.add_exception_handler(RateLimitExceeded, rate_limit_handler)


# Giao diện đọc lỗi ở khóa `error` (giữ nguyên như bản trước); `detail` giữ cho tương thích chuẩn FastAPI.
@app.exception_handler(StarletteHTTPException)
async def _http_exc(_request, exc):
    return JSONResponse(status_code=exc.status_code, content={'error': exc.detail, 'detail': exc.detail, **({'code': exc.code} if hasattr(exc, 'code') else {})},
                        headers=getattr(exc, 'headers', None))


@app.exception_handler(RequestValidationError)
async def _val_exc(_request, _exc):
    return JSONResponse(status_code=422, content={'error': 'Dữ liệu gửi lên không hợp lệ.', 'detail': 'Dữ liệu gửi lên không hợp lệ.'})


@app.exception_handler(Exception)
async def _any_exc(_request, exc):
    logging.getLogger(__name__).exception('Lỗi máy chủ', exc_info=exc)
    return JSONResponse(status_code=500, content={'error': 'Lỗi máy chủ.', 'detail': 'Lỗi máy chủ.'})


# Lỗi chưa bắt (vd. mất kết nối CSDL) phải trả 500 TRONG lớp CORS; nếu để lọt ra ngoài, phản hồi thiếu header CORS
# và trình duyệt chỉ báo "Failed to fetch". Đăng ký đầu tiên để nằm trong cùng.
class CatchErrorsMiddleware:
    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope['type'] != 'http':
            return await self.app(scope, receive, send)
        started = False

        async def send_wrapper(message):
            nonlocal started
            started = started or message['type'] == 'http.response.start'
            await send(message)

        try:
            await self.app(scope, receive, send_wrapper)
        except Exception as exc:   # noqa: BLE001
            if started:
                raise
            await (await _any_exc(None, exc))(scope, receive, send)


# Chặn thân request quá lớn (mẫu Word 2 MB ≈ 2,7 MB base64 vẫn lọt).
MAX_BODY = int(os.getenv('MAX_BODY_BYTES', str(5 * 1024 * 1024)))


class BodyLimitMiddleware:
    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope['type'] != 'http' or scope['method'] not in ('POST', 'PUT', 'PATCH'):
            return await self.app(scope, receive, send)
        chunks, size, more = [], 0, True
        while more:
            msg = await receive()
            if msg['type'] == 'http.disconnect':
                return
            chunks.append(msg.get('body', b''))
            size += len(chunks[-1])
            more = msg.get('more_body', False)
            if size > MAX_BODY:
                text = 'Dữ liệu gửi lên quá lớn (tối đa 5 MB).'
                return await JSONResponse({'error': text, 'detail': text}, status_code=413)(scope, receive, send)
        body = [{'type': 'http.request', 'body': b''.join(chunks), 'more_body': False}]

        async def replay():
            return body.pop() if body else await receive()

        await self.app(scope, replay, send)


# CORS: chỉ các web trong FRONTEND_URL (core/config.py). Xác thực bằng header Bearer nên không cần cookie.
app.add_middleware(CatchErrorsMiddleware)
app.add_middleware(BodyLimitMiddleware)
app.add_middleware(SlowAPIMiddleware)
app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=False,
    allow_methods=['GET', 'POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS'],
    allow_headers=['*'],
    expose_headers=['Content-Disposition', 'Retry-After'],
    max_age=7200,   # trình duyệt nhớ kết quả preflight OPTIONS lâu hơn
)
app.add_middleware(GZipMiddleware, minimum_size=500, compresslevel=3)
app.add_middleware(SecurityHeadersMiddleware)

app.include_router(api_router.router)
