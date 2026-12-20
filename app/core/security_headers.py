"""Header bảo mật cho mọi phản hồi HTTP (ASGI thuần: không dùng BaseHTTPMiddleware nên không thêm độ trễ/đệm thân phản hồi).

Chỉ thêm header CHƯA có sẵn (không ghi đè header do route đặt). HSTS chỉ gửi khi request đến qua HTTPS (Render gửi X-Forwarded-Proto).
API chỉ trả JSON nên không cần Content-Security-Policy.
"""
_STATIC = (
    (b'x-content-type-options', b'nosniff'),
    (b'x-frame-options', b'DENY'),
    (b'referrer-policy', b'strict-origin-when-cross-origin'),
    (b'permissions-policy', b'camera=(), microphone=(), geolocation=(), payment=()'),
    (b'cross-origin-opener-policy', b'same-origin'),
)
_HSTS = (b'strict-transport-security', b'max-age=15552000')   # 180 ngày, không includeSubDomains


class SecurityHeadersMiddleware:
    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope['type'] != 'http':
            return await self.app(scope, receive, send)
        https = scope.get('scheme') == 'https' or any(
            k == b'x-forwarded-proto' and v.split(b',')[0].strip().lower() == b'https' for k, v in scope.get('headers', ()))

        async def send_wrapper(message):
            if message['type'] == 'http.response.start':
                headers = list(message.get('headers', ()))
                have = {k.lower() for k, _ in headers}
                headers.extend(h for h in _STATIC if h[0] not in have)
                if https and _HSTS[0] not in have:
                    headers.append(_HSTS)
                message = {**message, 'headers': headers}
            await send(message)

        await self.app(scope, receive, send_wrapper)
